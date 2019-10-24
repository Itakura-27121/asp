<!-- config_timeinputctrl_set_main.asp -->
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
<% 
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"
Response.Clear()

'************************************************************************
'*  ファイル名		: config_timeinputctrl_set_main.asp
'*	機能概要		: ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定更新処理（登録、削除）
'*	備考			: 
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*  				: Rev 14.10.17 静紋ﾊﾟｽﾜｰﾄﾞ項目の追加 by 藤本
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************

Dim apintPhase
Dim apstrSysDate
Dim apintRowIndex
Dim apstrTargetNm	'--- 企業/店舗名称
Dim apstrCount1Nm	'--- カウント名称１
Dim apstrCount2Nm	'--- カウント名称２
Dim apstrCount3Nm	'--- カウント名称３

Dim apintStaff				'--- 従業員表示区分
Dim apintStaffNinsyo		'--- 個人認証方式
Dim apstrInShopBtnNm		'-- 入店ﾎﾞﾀﾝ名称
Dim apstrOutShopBtnNm       '-- 退店ﾎﾞﾀﾝ名称
Dim apintInShopBtnKbn       '-- 入店ﾎﾞﾀﾝ表示区分
Dim apintOutShopBtnKbn      '-- 退店ﾎﾞﾀﾝ表示区分
Dim apintCount1ViewKbn      '-- ｶｳﾝﾄ1表示区分
Dim apintCount2ViewKbn      '-- ｶｳﾝﾄ2表示区分
Dim apintCount3ViewKbn      '-- ｶｳﾝﾄ3表示区分
Dim apintWebScreenSizeKbn   '-- WEB画面ｻｲｽﾞ区分
Dim apstrJyomonPass			'-- 静紋ﾊﾟｽﾜｰﾄﾞ
Dim apstrJyomonPassVisible  '-- 静紋ﾊﾟｽﾜｰﾄﾞ削除ボタン表示制御

Dim apstrKigyoSetting()		'-- 企業基本設定

Dim apintKihonFlg	'--- 企業基本設定と同じ設定かのﾌﾗｸﾞ（企業基本設定と 0：同じ、1：異なる）
Dim apintErrorCd	'--- ｴﾗｰｺｰﾄﾞ


	'セッションチェック
	If Not(cfValidateSessionConnection) Then
		Response.End()
	End If
	' ﾒｲﾝ処理
	Call asMain
	
	If Not afUpdate_timeInputCtrl() Then
		Call asReturnErrorHtml_TimeinputCtrl(-99)
		Response.End()
	End If
	
	'--- ﾃﾞｰﾀ更新分を一覧画面に反映
	call asMakehtml_partsMain_timeInputCtrl

Sub asMain()
'************************************************************************
'*  関数名　　		: Sub asMain() 
'*  機能概要　		: ﾒｲﾝ処理
'*  引数　　　		: 無し
'*  備考　　　		:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'************************************************************************
Dim objBASP

	'----------------------------------------------
	'　引継ぎ項目値の取得、初期値設定など
	'----------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	
	apstrSysDate    = cfSetDatetime()		'--- システム日付
	apintPhase		= Request("hidPhase")	'--- フェーズ（更新、削除）

	agstrUserId		= CStr(Session("LogonID"))
	agstrKigyoCd	= Request("hidKigyoCd")
	agstrTenpoCd	= Request("hidTenpoCd")
	apintRowIndex	= Request("hidRowIndex")
	apstrTargetNm	= objBASP.Base64(Trim(CStr(Request("hidTargetNm"))), 5)

	apstrCount1Nm	= objBASP.Base64(Trim(CStr(Request("hidCount1Nm"))), 5)
	apstrCount2Nm	= objBASP.Base64(Trim(CStr(Request("hidCount2Nm"))), 5)
	apstrCount3Nm	= objBASP.Base64(Trim(CStr(Request("hidCount3Nm"))), 5)
	
	apintStaff				= Request("hidrdoStaffKbn")
	apintStaffNinsyo		= Request("hidrdoStaffNinsyoKbn")
	apstrInShopBtnNm		= objBASP.Base64(Trim(CStr(Request("hidtxtInShopBtnNm"))), 5)
	apstrOutShopBtnNm		= objBASP.Base64(Trim(CStr(Request("hidtxtOutShopBtnNm"))), 5)
	apintInShopBtnKbn		= Request("hidrdoInShopBtnKbn")
	apintOutShopBtnKbn		= Request("hidrdoOutShopBtnKbn")
	apintCount1ViewKbn		= Request("hidrdoCount1ViewKbn")
	apintCount2ViewKbn		= Request("hidrdoCount2ViewKbn")
	apintCount3ViewKbn		= Request("hidrdoCount3ViewKbn")
	apintWebScreenSizeKbn	= Request("hidrdoWebScreenSizeKbn")
	apstrJyomonPass			= Request("hidJyomonPass")
	apstrJyomonPassVisible  = Request("hidJyomonPassDelVisible")
	
	apintErrorCd	= 0

	Set objBASP = Nothing
	
End Sub
%>

<%
Function afUpdate_timeInputCtrl()
'************************************************************************
'*	関数名			: Function afUpdate_timeInputCtrl
'*	機能概要		: データの更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xRecCnt
Dim xResultCode
	
	afUpdate_timeInputCtrl = False

    Call csCollectOperationLog("ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定更新")
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_timeInputCtrl = True
		Exit Function
	End If
	
	
	'DB接続
	If Not(cfConnectDatabase) Then
		afUpdate_timeInputCtrl = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "afUpdate_timeInputCtrl(config_timeInputctrl_set_save.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Exit Function
	End If

	objConn.BeginTrans			'トランザクション
	
	'SQL文
	xStr = " DELETE FROM M_ﾀｲﾑﾚｺｰﾀﾞｰ"
	xStr = xStr & " WHERE 企業CD=" & agstrKigyoCd & " AND 店舗CD=" & agstrTenpoCd
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_timeInputCtrl(config_timeInputctrl_set_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
    Case Else
        'SQL_NG
		objConn.RollbackTrans
        If cfSystemRetryPossible(xResultCode) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
		Exit Function
    End Select

	If CLng(apintPhase) = P_CON_PHASE_UPDATE Then
		apintKihonFlg = 0

		'--- 企業基本設定データの取得
		xStr = ""
		xStr = xStr & " SELECT"
		xStr = xStr & 	" 従業員表示区分"
		xStr = xStr & 	" ,個人認証方式ﾌﾗｸﾞ"
		xStr = xStr & 	" ,入店ﾎﾞﾀﾝ名称"
		xStr = xStr & 	" ,退店ﾎﾞﾀﾝ名称"
		xStr = xStr & 	" ,入店ﾎﾞﾀﾝ表示区分"
		xStr = xStr & 	" ,退店ﾎﾞﾀﾝ表示区分"
		xStr = xStr & 	" ,ｶｳﾝﾄ1表示区分"
		xStr = xStr & 	" ,ｶｳﾝﾄ2表示区分"
		xStr = xStr & 	" ,ｶｳﾝﾄ3表示区分"
		xStr = xStr &	" ,WEB画面ｻｲｽﾞ区分"
		xStr = xStr & " FROM M_ﾀｲﾑﾚｺｰﾀﾞｰ"
		xStr = xStr & " WHERE 企業CD = " & agstrKigyoCd
		xStr = xStr & " AND 店舗CD = 0" 
        xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xTemp,apstrKigyoSetting, "afUpdate_timeInputCtrl(config_timeInputctrl_set_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			if isNull(apstrKigyoSetting(0,0)) then apstrKigyoSetting(0,0)="0" end if
			if isNull(apstrKigyoSetting(1,0)) then apstrKigyoSetting(1,0)="0" end if
			if isNull(apstrKigyoSetting(2,0)) then apstrKigyoSetting(2,0)="" end if
			if isNull(apstrKigyoSetting(3,0)) then apstrKigyoSetting(3,0)="" end if
			if isNull(apstrKigyoSetting(4,0)) then apstrKigyoSetting(4,0)="1" end if
			if isNull(apstrKigyoSetting(5,0)) then apstrKigyoSetting(5,0)="1" end if
			if isNull(apstrKigyoSetting(6,0)) then apstrKigyoSetting(6,0)="1" end if
			if isNull(apstrKigyoSetting(7,0)) then apstrKigyoSetting(7,0)="1" end if
			if isNull(apstrKigyoSetting(8,0)) then apstrKigyoSetting(8,0)="1" end if
			if isNull(apstrKigyoSetting(9,0)) then apstrKigyoSetting(9,0)="0" end if
        Case SQL_DATA_NONE
			redim preserve apstrKigyoSetting(9,0)
			apstrKigyoSetting(0,0)="0"
			apstrKigyoSetting(1,0)="0"
			apstrKigyoSetting(2,0)=""
			apstrKigyoSetting(3,0)=""
			apstrKigyoSetting(4,0)="1"
			apstrKigyoSetting(5,0)="1"
			apstrKigyoSetting(6,0)="1"
			apstrKigyoSetting(7,0)="1"
			apstrKigyoSetting(8,0)="1"
			apstrKigyoSetting(9,0)="0"
        Case Else
            'SQL_NG
			objConn.RollbackTrans
            If cfSystemRetryPossible(xResultCode) Then
	    		agstrMessage = MSG_ERR001
            Else
    			agstrMessage = MSG_ERR057
            End If
			Exit Function
        End Select
		
		'--- 企業基本設定との比較（企業基本設定は無条件に更新）
		if not(afDataCompare) then
			apintKihonFlg = 1
			
			xStr = ""
			xStr = xStr & " INSERT INTO M_ﾀｲﾑﾚｺｰﾀﾞｰ ("
			xStr = xStr &	" 企業CD,店舗CD,従業員表示区分,個人認証方式ﾌﾗｸﾞ"
			xStr = xStr &	" ,入店ﾎﾞﾀﾝ名称,退店ﾎﾞﾀﾝ名称,入店ﾎﾞﾀﾝ表示区分,退店ﾎﾞﾀﾝ表示区分"
			xStr = xStr &	" ,ｶｳﾝﾄ1表示区分,ｶｳﾝﾄ2表示区分,ｶｳﾝﾄ3表示区分,WEB画面ｻｲｽﾞ区分"
			xStr = xStr &	" ,ﾕｰｻﾞID,更新日付) "
			xStr = xStr & " VALUES (" & clng(agstrKigyoCd) & "," & CLng(agstrTenpoCd)
			xStr = xStr & "," & CLng(apintStaff) & "," & CLng(apintStaffNinsyo)
			xStr = xStr & ",'" & apstrInShopBtnNm & "','" & apstrOutShopBtnNm & "'"
			xStr = xStr & "," & CLng(apintInShopBtnKbn) & "," & CLng(apintOutShopBtnKbn)
			xStr = xStr & "," & CLng(apintCount1ViewKbn) & "," & CLng(apintCount2ViewKbn)
			xStr = xStr & "," & CLng(apintCount3ViewKbn) & "," & CLng(apintWebScreenSizeKbn)
			xStr = xStr & ",'" & agstrUserId & "','" & agstrCreateDate & "')"

            xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_timeInputCtrl(config_timeInputctrl_set_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
            Select Case xResultCode
            Case SQL_SUCCESS
            Case Else
                'SQL_NG
		        objConn.RollbackTrans
                If cfSystemRetryPossible(xResultCode) Then
    		        agstrMessage = MSG_ERR001
                Else
    		        agstrMessage = MSG_ERR057
                End If
		        Exit Function
            End Select
			
		end if
	end if
	Call asOutputDebugModeSqlLogTxt("afUpdate_timeInputCtrl(config_inputctrl_set_main.asp)")
		
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	objConn.CommitTrans		'コミット
	
	'DB切断
	Call cfCloseDatabase

	afUpdate_timeInputCtrl = true
	
End Function
%>

<%
Function afDataCompare()
'************************************************************************
'*	関数名			: afDataCompare 
'*	機能概要		: 企業基本設定との比較
'*	引数			: xCheck	:企業基本設定ﾃﾞｰﾀ
'*	備考			: 企業基本設定は無条件に更新
'*	更新履歴		: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************

	afDataCompare = false

	if clng(agstrTenpoCd) = 0 then exit function
	if CLng(apstrKigyoSetting(0,0)) = CLng(apintStaff) then exit function
	if CLng(apstrKigyoSetting(1,0)) = CLng(apintStaffNinsyo) then exit function
	if apstrKigyoSetting(2,0) = apstrInShopBtnNm then exit function
	if apstrKigyoSetting(3,0) = apstrOutShopBtnNm then exit function
	if CLng(apstrKigyoSetting(4,0)) = CLng(apintInShopBtnKbn) then exit function
	if CLng(apstrKigyoSetting(5,0)) = CLng(apintOutShopBtnKbn) then exit function
	if CLng(apstrKigyoSetting(6,0)) = CLng(apintCount1ViewKbn) then exit function
	if CLng(apstrKigyoSetting(7,0)) = CLng(apintCount2ViewKbn) then exit function
	if CLng(apstrKigyoSetting(8,0)) = CLng(apintCount3ViewKbn) then exit function
	if CLng(apstrKigyoSetting(9,0)) = CLng(apintWebScreenSizeKbn) then exit function

	afDataCompare = true

End Function
%>

<%
Sub asMakehtml_partsMain_timeInputCtrl()
'************************************************************************
'*	関数名			: asMakehtml_partsMain_timeInputCtrl 
'*	機能概要		: Html作成（ﾀｲﾑﾚｺｰﾀﾞｰ入力制御設定一覧の設定更新部分）
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*					: Rev 12.7.27 ﾀｲﾑﾚｺｰﾀﾞｰのﾎﾞﾀﾝの改善 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'************************************************************************
Dim xStaff
Dim xStaffNinsyo
Dim xInShopBtnNm		'-- 入店ﾎﾞﾀﾝ名称
Dim xOutShopBtnNm       '-- 退店ﾎﾞﾀﾝ名称
Dim xInShopBtnKbn       '-- 入店ﾎﾞﾀﾝ表示区分
Dim xOutShopBtnKbn      '-- 退店ﾎﾞﾀﾝ表示区分
Dim xCount1ViewKbn      '-- ｶｳﾝﾄ1表示区分
Dim xCount2ViewKbn      '-- ｶｳﾝﾄ2表示区分
Dim xCount3ViewKbn      '-- ｶｳﾝﾄ3表示区分
Dim xWebScreenSizeKbn   '-- WEB画面ｻｲｽﾞ区分

Dim xCol_BtnNmView		'-- ボタン名称／表示（入店）
Dim xCol_CountView		'-- カウント表示

Dim xClass
Dim xheight


	If CLng(apintPhase) = P_CON_PHASE_UPDATE Then
	
		if apintKihonFlg = 0 then
		'--- 企業基本設定と同じ設定の場合設定情報を表示しない
			xStaff				= ""
			xStaffNinsyo		= ""
			xCol_BtnNmView		= ""
			xCol_CountView		= ""
			xWebScreenSizeKbn	= ""
			
		else
			'--- 従業員選択
			select case apintStaff
			case "0"
				xStaff = "入力"
			case "1"
				xStaff = "一覧"
			case else
				if agstrTenpoCd = 0 then
					xStaff = "入力"
				else
					xStaff = ""
				end if
			end select
			
			'--- 個人認証方式
			select case apintStaffNinsyo
			case "0"
				xStaffNinsyo = "なし"
			case "1"
				xStaffNinsyo = "パスワード"
			case "2"
				xStaffNinsyo = "静紋"
			case "3"
				xStaffNinsyo = "静紋（常時）"
			case else
				if agstrTenpoCd = 0 then
					xStaffNinsyo = "なし"
				else
					xStaffNinsyo = ""
				end if
			end select
			
			'--- 入店ボタン名称
			if apstrInShopBtnNm <> "" then
				apstrInShopBtnNm = apstrInShopBtnNm & " ／ "
			end if

			'--- 入店ボタン表示
			select case apintInShopBtnKbn
			case "0"
				xInShopBtnKbn = "非表示"
			case "1"
				xInShopBtnKbn = "表示"
			case else
				if agstrTenpoCd = 0 then
					xInShopBtnKbn = "表示"
				else
					xInShopBtnKbn = ""
				end if
			end select		
		
			'--- 退店ボタン名称
			if apstrOutShopBtnNm <> "" then
				apstrOutShopBtnNm = apstrOutShopBtnNm & " ／ "
			end if

			'--- 退店ボタン表示
			select case apintOutShopBtnKbn
			case "0"
				xOutShopBtnKbn = "非表示"
			case "1"
				xOutShopBtnKbn = "表示"
			case else
				if agstrTenpoCd = 0 then
					xOutShopBtnKbn = "表示"
				else
					xOutShopBtnKbn = ""
				end if
			end select

			'--- ボタン名称／表示
			if apstrInShopBtnNm = "" and xInShopBtnKbn = "" then
				xCol_BtnNmView = ""
			else
				xCol_BtnNmView = "入店：" & apstrInShopBtnNm & xInShopBtnKbn
			end if
			if not(apstrOutShopBtnNm = "" and xOutShopBtnKbn = "") then
				if xCol_BtnNmView = "" then
					xCol_BtnNmView = "退店：" & apstrOutShopBtnNm & xOutShopBtnKbn
				else
					xCol_BtnNmView = xCol_BtnNmView & "<br>退店：" & apstrOutShopBtnNm & xOutShopBtnKbn
				end if
			end if
			'--- カウント1表示
			select case apintCount1ViewKbn
			case "0"
				xCount1ViewKbn = apstrCount1Nm & "：非表示"
			case "1"
				xCount1ViewKbn = apstrCount1Nm & "：表示"
			case else
				if agstrTenpoCd = 0 then
					xCount1ViewKbn = apstrCount1Nm & "：表示"
				else
					xCount1ViewKbn = ""
				end if
			end select
	
			'--- カウント2表示
			select case apintCount2ViewKbn
			case "0"
				xCount2ViewKbn = apstrCount2Nm & "：非表示"
			case "1"
				xCount2ViewKbn = apstrCount2Nm & "：表示"
			case else
				if agstrTenpoCd = 0 then
					xCount2ViewKbn = apstrCount2Nm & "：表示"
				else
					xCount2ViewKbn = ""
				end if
			end select
	
			'--- カウント3表示
			select case apintCount3ViewKbn
			case "0"
				xCount3ViewKbn = apstrCount3Nm & "：非表示"
			case "1"
				xCount3ViewKbn = apstrCount3Nm & "：表示"
			case else
				if agstrTenpoCd = 0 then
					xCount3ViewKbn = apstrCount3Nm & "：表示"
				else
					xCount3ViewKbn = ""
				end if
			end select
		
			'-- カウント表示
			if xCount1ViewKbn <> "" then xCol_CountView = xCount1ViewKbn
			if xCount2ViewKbn <> "" then
				if xCol_CountView = "" then 
					xCol_CountView = xCount2ViewKbn
				else
					xCol_CountView = xCol_CountView & "<br>" & xCount2ViewKbn
				end if
			end if
			if xCount3ViewKbn <> "" then
				if xCol_CountView = "" then 
					xCol_CountView = xCount3ViewKbn
				else
					xCol_CountView = xCol_CountView & "<br>" & xCount3ViewKbn
				end if
			end if
	
			'--- WEB画面サイズ
			select case apintWebScreenSizeKbn
			case "0"
				xWebScreenSizeKbn = "標準（1200×800）"
			case "1"
				xWebScreenSizeKbn = "800×600"
			case else
				if agstrTenpoCd = 0 then
					xWebScreenSizeKbn = "標準（1200×800）"
				else
					xWebScreenSizeKbn = ""
				end if
			end select

			if xCol_CountView = "" then
				xheight = ""
			else
				xheight = "height:45px"
			end if

		end if
	else
		if agstrTenpoCd = 0 then
			xStaff				= "入力"
			xStaffNinsyo		= "なし"
			xCol_BtnNmView		= "入店： ／ 表示<br>退店： ／ 表示"
			xCol_CountView		= apstrCount1Nm & "：表示<br>" & apstrCount2Nm & "：表示<br>" & apstrCount3Nm & "：表示"
			xWebScreenSizeKbn	= "通常（1200×800）"
			
			xheight = "height:40px"
		else
			xStaff				= ""
			xStaffNinsyo		= ""
			xCol_BtnNmView		= ""
			xCol_CountView		= ""
			xWebScreenSizeKbn	= ""

			xheight = ""
		end if
	end if

	if agstrTenpoCd = 0 then
		xClass = "sub_cell_header3"
	%>
		<!-- 企業基本設定 -->
		<td class="cell_field sub_cell_header3" nowrap style="<%= xheight %>" colspan="2">&nbsp;
			<span class="forLinkText" onclick="asjOpenTimeCtrlSet('<%= agstrKigyoCd %>','0','0','<%= Request("hidFCOwnerKigyoCD") %>');"><%= apstrTargetNm %></span>
		</td>
	<%
	else
		xClass = ""
	%>
		<!-- 店舗CD -->
		<td class="cell_field cell_right" nowrap  style="<%= xheight %>"><%= agstrTenpoCd %>
		<!-- 店舗名 -->
		<td class="cell_field" nowrap>
			<span class="forLinkText" onclick="asjOpenTimeCtrlSet('<%= agstrKigyoCd %>','<% = agstrTenpoCd %>','<%= apintRowIndex %>','<%= Request("hidFCOwnerKigyoCD") %>');"><%= cfSetSpace(apstrTargetNm) %></span>
		</td>
	<% end if %>
	<td class="cell_field cell_center <%= xClass %>" nowrap><%= xStaff %></td>			<!-- 従業員選択 -->
	<td class="cell_field cell_center <%= xClass %>" nowrap><%= xStaffNinsyo %></td>	<!-- 静紋認証方式 -->
	<td class="cell_field <%= xClass %>" nowrap><%=xCol_BtnNmView%></td>
	<td class="cell_field <%= xClass %>" nowrap><%=xCol_CountView%></td>
	<td class="cell_field cell_center <%= xClass %>" nowrap><%=xWebScreenSizeKbn%></td>
		<% If( CStr(Session("ComType")) = CON_ASPIT )Then %>
			<td class="cell_field cell_center  <%= xClass %>" nowrap><span id="strPassword_<%= agstrTenpoCd %>"><% = apstrJyomonPass %></span></td>
			<td class="cell_field cell_center  <%= xClass %>" nowrap>
			<img src="<% = P_CON_IMG_PASSWORD_DEL %>" id="imgPasswordDel_<%= agstrTenpoCd %>" alt="ﾊﾟｽﾜｰﾄﾞ削除" 
						class="img_button" style="visibility:<% = apstrJyomonPassVisible %>;" onclick="asPassDel(<%=agstrKigyoCd%>,<%=agstrTenpoCd%>);"  />
			</td>
		<% ElseIf( CStr(Session("ComType")) = CON_HONBU )Then %>
			<td class="cell_field cell_center  <%= xClass %>" nowrap>
			<img src="<% = P_CON_IMG_PASSWORD_DEL %>" id="imgPasswordDel_<%= agstrTenpoCd %>" alt="ﾊﾟｽﾜｰﾄﾞ削除" 
						class="img_button" style="visibility:<% = apstrJyomonPassVisible %>;" onclick="asPassDel(<%=agstrKigyoCd%>,<%=agstrTenpoCd%>);"  />
			</td>
		<% End If %>

	<input type="hidden" id="hidReturnCode" value="<%= apintErrorCd %>">
	<input type="hidden" id="hidTenpoCd" name="hidTenpoCd" value="<%= CStr(Request("hidTenpoCd")) %>" />

<%
End Sub
%>

<%
Sub asReturnErrorHtml_TimeinputCtrl(xReturnCode)
'************************************************************************
'*  関数名　　		: Sub asReturnErrorHtml_TimeinputCtrl() 
'*  機能概要　		: 呼び出し元にコードを返却する
'*  引数　　　		: xReturnCode：返却コード
'*  備考　　　		: 
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'************************************************************************
		
	'HTMLレスポンスの生成
	If xReturnCode <> 0 Then
		Response.Clear()
		Response.ContentType = "text/html"
		Response.Charset = "Shift_JIS"
%>
		<div>
			  <input type="hidden" id="hidReturnCode" value="<% = xReturnCode %>">
		</div>
<%
		Response.End
	End If
End Sub
%>
