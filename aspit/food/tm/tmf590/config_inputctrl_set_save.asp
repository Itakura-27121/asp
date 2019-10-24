<!-- config_inputctrl_set_save.asp -->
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

<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->

<!--#INCLUDE FILE="0common_vbscript.asp"-->
<% 
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"
Response.Clear()

'************************************************************************
'*  ファイル名		: config_inputctrl_set_save.asp
'*	機能概要		: 勤怠入力制御設定更新処理（登録、削除）
'*	備考			: 
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.8.10  部署管理単位項目と時間表示方法項目の追加 by 力久
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Const CON_TENPOCD = 0		' 店舗CD
Const CON_TENPONM = 1		' 店舗名称
Const CON_KIGYONM = 2		' 企業名称
Const CON_SHIME = 3			' 締日(店舗単位)
Const CON_SHIME_PA = 4		' PA締日(店舗単位)
Const CON_GETUDOFLG = 5		' 月度
Const CON_GETUDOFLG_PA = 6	' PA月度
Const CON_KBN = 7			' 社員区分(店舗単位)
Const CON_DAY = 8			' 社員日数(店舗単位)
Const CON_DATE = 9			' 社員日付(店舗単位)
Const CON_KBN_PA = 10		' PA区分(店舗単位)
Const CON_DAY_PA = 11		' PA日数(店舗単位)
Const CON_DATE_PA = 12		' PA日付(店舗単位)
Const CON_SHIMEDAY = 13		' 締年月度(企業単位)
Const CON_SHIMEDAY_PA = 14	' PA締年月度(企業単位)
Const CON_KKBN = 15			' 社員区分(企業単位)
Const CON_KDAY = 16			' 社員日数(企業単位)
Const CON_KDATE = 17		' 社員日付(企業単位)
Const CON_KKBN_PA = 18		' PA区分(企業単位)
Const CON_KDAY_PA = 19		' PA日数(企業単位)
Const CON_KDATE_PA = 20		' PA日付(企業単位)

Dim apintPhase
Dim apstrSysDate
Dim apintRowIndex
Dim apstrTargetNm

Dim apintKensakuHoko		'--- 検索方向
Dim apintHyojiKensu			'--- 表示件数
Dim apintRcdNum				'--- 検索開始レコード位置
Dim aplngInputCtrlCnt		'--- 勤怠コントロールマスタ件数
Dim apstrInputCtrlTbl()		'--- 勤怠コントロールマスタデータ

Dim apintCtrlKbn		'--- 制御方法
Dim apintNissu			'--- 詳細設定：日数
Dim apstrDate			'--- 詳細設定：日付
Dim apintYear			'--- 詳細設定：日付-年
Dim apintMonth			'--- 詳細設定：日付-月
Dim apintDay			'--- 詳細設定：日付-日
Dim apintCtrlKbn_PA		'--- 制御方法(PA)
Dim apintNissu_PA		'--- 詳細設定(PA)：日数
Dim apstrDate_PA		'--- 詳細設定(PA)：日付
Dim apintYear_PA		'--- 詳細設定(PA)：日付-年
Dim apintMonth_PA		'--- 詳細設定(PA)：日付-月
Dim apintDay_PA			'--- 詳細設定(PA)：日付-日

Dim apintErrorCd		'--- ｴﾗｰｺｰﾄﾞ


	'セッションチェック
	If Not(cfValidateSessionConnection) Then
		Response.End()
	End If
		
	' ﾒｲﾝ処理
	Call asMain
	
	If Not afUpdate_inputCtrl() Then
		Call asReturnErrorHtml_inputCtrl(-99)
		Response.End()
	End If
	
	'--- ﾃﾞｰﾀ更新分を一覧画面に反映
	call asMakehtml_partsMain_inputCtrl

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.10.5 新規作成 by 高木
'************************************************************************
Dim objBASP

	'----------------------------------------------
	'　引継ぎ項目値の取得、初期値設定など
	'----------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	
	apstrSysDate    = cfSetDatetime()		'--- システム日付
	apintPhase		= Request("hidPhase")	'--- フェーズ（更新、削除）

	apstrKitenbi	= Request("hidKitenbi")
	agstrUserId		= CStr(Session("LogonID"))
	apintFcKbn		= CLng(Right(Session("PROCID"),1))
	apintTenpoKbn	= 9
	agstrKigyoCd	= Request("hidKigyoCd")
	agstrTenpoCd	= Request("hidTenpoCd")
	apintRowIndex	= Request("hidRowIndex")
	apstrTargetNm	= objBASP.Base64(Trim(CStr(Request("hidTargetNm"))), 5)
	
	apintHyojiKensu		= Request("hidHyojiKensu")
	apintKensakuHoko	= 1
	apintRcdNum			= CLng(apintHyojiKensu) * (CLng(Request("hidPage")) - 2)

	apintCtrlKbn	= Request("hidrdoCtrlKbn")
	apintNissu		= Request("hidselNissu")
	apintYear		= Request("hidYear")
	apintMonth		= objBASP.Base64(Trim(CStr(Request("hidMonth"))), 5)
	apintDay		= objBASP.Base64(Trim(CStr(Request("hidDay"))), 5)
	apstrDate		= objBASP.Base64(Trim(CStr(Request("hidDate"))), 5)

	apintCtrlKbn_PA		= Request("hidrdoCtrlKbn_PA")
	apintNissu_PA		= Request("hidselNissu_PA")
	apintYear_PA		= Request("hidYear_PA")
	apintMonth_PA		= objBASP.Base64(Trim(CStr(Request("hidMonth_PA"))), 5)
	apintDay_PA			= objBASP.Base64(Trim(CStr(Request("hidDay_PA"))), 5)
	apstrDate_PA		= objBASP.Base64(Trim(CStr(Request("hidDate_PA"))), 5)

	apintErrorCd	= 0
	
	Set objBASP = Nothing
	
End Sub
%>

<%
Function afUpdate_inputCtrl()
'************************************************************************
'*	関数名			: Function afUpdate_inputCtrl
'*	機能概要		: データの更新
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************

Dim xRecCnt

Dim xCheck()
Dim xTemp
Dim xDaySpan
Dim xDate
Dim xResultCode
	
	afUpdate_inputCtrl = False

    Call csCollectOperationLog("勤怠入力制御設定更新")
	
	If agblnDummyMode Then
		'ダミー時は処理なし
		afUpdate_inputCtrl = True
		Exit Function
	End If
	
	'DB接続
	If Not(cfConnectDatabase) Then
		afUpdate_inputCtrl = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "afUpdate_inputCtrl(config_inputctrl_set_save.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Exit Function
	End If

	objConn.BeginTrans			'トランザクション
	
	'SQL文
	xStr = " DELETE FROM M_勤怠ｺﾝﾄﾛｰﾙ"
	xStr = xStr & " WHERE 企業CD=" & agstrKigyoCd & " AND 店舗CD=" & agstrTenpoCd
	'SQL実行
    xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_inputCtrl(config_inputctrl_set_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
		' 社員について情報を登録
		xStr = " SELECT 区分,日数,日付 FROM M_勤怠ｺﾝﾄﾛｰﾙ "
		xStr = xStr & " WHERE 企業CD=" & agstrKigyoCd
		xStr = xStr & " AND 店舗CD=0 AND PA識別ﾌﾗｸﾞ=0" 
        xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xTemp, xCheck, "afUpdate_inputCtrl(config_inputctrl_set_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			if isNull(xCheck(1,0)) then
				xCheck(1,0)=""
			end if
        Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			redim preserve xCheck(2,0)
			xCheck(0,0)="0"
			xCheck(1,0)=""
			xCheck(2,0)=""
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

		select case apintCtrlKbn
		case 0
			xDaySpan = ""
			xDate = ""
		case 1
			xDaySpan = CLng(apintNissu)
			xDate = ""
		case 2
			xDaySpan = ""
			xDate = apstrDate
		end select

		if not(cstr(xCheck(0,0)) = apintCtrlKbn and cstr(xCheck(1,0)) = cstr(xDaySpan) and cstr(xCheck(2,0)) = xDate) then
			if not(apintCtrlKbn = "0" and clng(agstrTenpoCd) = 0) then
				if xDaySpan="" then
					xDaySpan="null"
				end if
				xStr = " INSERT INTO M_勤怠ｺﾝﾄﾛｰﾙ (企業CD,店舗CD,区分,ﾕｰｻﾞID,更新日付,日数,日付,PA識別ﾌﾗｸﾞ) "
				xStr = xStr & " VALUES (" & agstrKigyoCd & "," & agstrTenpoCd & ","  & apintCtrlKbn
				xStr = xStr & ",'" & agstrUserId & "','" & agstrCreateDate & "'"
				xStr = xStr & "," & xDaySpan & ",'" & xDate & "',0)"

                xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_inputCtrl(config_inputctrl_set_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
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

		' 変数に初期値を設定
		xDate = ""
		xDaySpan = ""
		xStr = ""
		xTemp = ""
		' PAについて情報を登録
		xStr = " SELECT 区分,日数,日付 FROM M_勤怠ｺﾝﾄﾛｰﾙ "
		xStr = xStr & " WHERE 企業CD=" & agstrKigyoCd
		xStr = xStr & " AND 店舗CD=0 AND PA識別ﾌﾗｸﾞ=1" 
        xResultCode = cfSelectArrayData_CPT(xStr, Nothing, xTemp, xCheck, "afUpdate_inputCtrl(config_inputctrl_set_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
			if isNull(xCheck(1,0)) then
				xCheck(1,0)=""
			end if
        Case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			redim preserve xCheck(2,0)
			xCheck(0,0)="0"
			xCheck(1,0)=""
			xCheck(2,0)=""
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

		select case apintCtrlKbn_PA
		case 0
			xDaySpan = ""
			xDate = ""
		case 1
			xDaySpan = CLng(apintNissu_PA)
			xDate = ""
		case 2
			xDaySpan = ""
			xDate = apstrDate_PA
		end select

		if not(cstr(xCheck(0,0)) = apintCtrlKbn_PA and cstr(xCheck(1,0)) = cstr(xDaySpan) and cstr(xCheck(2,0)) = xDate) then
			if not(apintCtrlKbn_PA = "0" and clng(agstrTenpoCd) = 0) then
				if xDaySpan="" then
					xDaySpan="null"
				end if
				xStr = " INSERT INTO M_勤怠ｺﾝﾄﾛｰﾙ (企業CD,店舗CD,区分,ﾕｰｻﾞID,更新日付,日数,日付,PA識別ﾌﾗｸﾞ) "
				xStr = xStr & " VALUES (" & agstrKigyoCd & "," & agstrTenpoCd & ","  & apintCtrlKbn_PA
				xStr = xStr & ",'" & agstrUserId & "','" & agstrCreateDate & "'"
				xStr = xStr & "," & xDaySpan & ",'" & xDate & "',1)"

                xResultCode = cfExecuteSql_CPT(xStr, Nothing, xRecCnt, "afUpdate_inputCtrl(config_inputctrl_set_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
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
	End If
	Call asOutputDebugModeSqlLogTxt("afUpdate_inputCtrl(config_inputctrl_set_main.asp)")
		
	Call csInsLog(1, xStr, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	objConn.CommitTrans		'コミット
	
	'DB切断
	Call cfCloseDatabase

	afUpdate_inputCtrl = true
	
End Function
%>

<%
Sub asMakehtml_partsMain_inputCtrl()
'************************************************************************
'*	関数名			: asMakehtml_partsMain_inputCtrl 
'*	機能概要		: Html作成（勤怠入力制御設定一覧の設定更新部分）
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'************************************************************************

	'DB接続
	If Not(cfConnectDatabase) Then
		afUpdate_inputCtrl = MSG_ERR001
		'エラーログ
		Call csOutputLogTxt(err.number, "asMakehtml_partsMain_inputCtrl(config_inputctrl_set_save.asp):" & err.Description, "Error", P_CON_LOG_NAME)
		Exit Sub
	End If

	'明細リスト作成
	If Not(afGetMeisaiInputCtrlList_save()) Then
		Call cfCloseDatabase
		Call asReturnErrorHtml_inputCtrl(-99)
		Response.End()
		Exit Sub
	End If
		
	'DB切断
	Call cfCloseDatabase

	Call asMakeHtml_partsMain_List

End Sub
%>

<%
Sub asMakeHtml_partsMain_List()
'************************************************************************
'*	関数名			: asMakeHtml_partsMain_List 
'*	機能概要		: Html作成（勤怠入力制御設定一覧の表示企業・店舗）
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'************************************************************************
Dim xShime
Dim xPAShime
Dim xSyosai
Dim xPASyosai
Dim xSettei				'--- 制御方法
Dim xPASettei			'--- 制御方法(PA)
Dim xOkDay
Dim xPAOkDay
Dim xShimeNextDay
Dim xPAShimeNextDay
Dim xNextDay
Dim xPANextDay
Dim xStartGetudo
Dim xEndGetudo

Dim xIdx
DIm xHeaderName


	'--- 修正可能日付ヘッダー表示
	xHeaderName = "修正可能日付【" & Format(now,"yyyy/mm/dd") & " 現在】"

%>
	<div id="idMeisai_inputCtrl_Upd">
	<table id="tblMain" class="tbl_radius tbl_shadow tbl_border"  width="810px">

	<tr>
		<td width="60px" class="cell_header cell_center" nowrap>店舗CD</td>
		<td width="200px" class="cell_header cell_center" nowrap>店　舗　名　称</td>
		<td width="60px" class="cell_header cell_center" nowrap>締日</td>
		<td width="60px" class="cell_header cell_center" nowrap>区分</td>
		<td width="90px" class="cell_header cell_center" nowrap>制御方法</td>
		<td width="120px" class="cell_header cell_center" nowrap>詳細設定</td>
		<td width="220px" class="cell_header cell_center" nowrap><%= xHeaderName %></td>
	</tr>

	<% '企業基本設定( 店舗CD = 0  OR 店舗絞り込み無し)
	If( CStr(Request("hidTenpoCd")) = "0" Or CStr(Request("hidTenpoCd")) = "" Or CStr(Request("hidTenpoShiborikomiFlg")) = "0")Then
		select case apstrInputCtrlTbl(CON_KKBN,0)
		case "1"
			xSettei  = "日数指定"
			xSyosai	 = apstrInputCtrlTbl(CON_KDAY,0) & "日"
			xNextDay = Format(Dateadd("d",-1*CLng(apstrInputCtrlTbl(CON_KDAY,0))+1,now),"yyyy/mm/dd")
		case "2"
			xSettei="日付指定"
			xSyosai=apstrInputCtrlTbl(CON_KDATE,0)
			xNextDay=Format(Dateadd("d",1,apstrInputCtrlTbl(CON_KDATE,0)),"yyyy/mm/dd")
		case else
			xSettei="勤怠締日"
			xSyosai="&nbsp;"
		end select 
		%>
		<tr id="divInputCtrlListRow1_0">
			<td class="cell_field sub_cell_header3" nowrap rowspan="2" colspan="3">&nbsp;
				<span class="forLinkText" onclick="asjOpenCtrlSet('<%= agstrKigyoCd %>','0','0');"><%= apstrInputCtrlTbl(CON_KIGYONM,0) %></span>
			</td>
			<td class="cell_field cell_center sub_cell_header3" nowrap>社員</td>
			<!--設定-->
			<td class="cell_field cell_center sub_cell_header3" nowrap><%=xSettei%></td>
			<!--設定詳細-->
			<td class="cell_field sub_cell_header3" nowrap><%=xSyosai%></td>
			<td class="cell_field sub_cell_header3" nowrap>&nbsp;</td>
		</tr>
		<%
		select case apstrInputCtrlTbl(CON_KKBN_PA,0)
		case "1"
			xSettei="日数指定"
			xSyosai=apstrInputCtrlTbl(CON_KDAY_PA,0) & "日"
			xPANextDay=Format(Dateadd("d",-1*CLng(apstrInputCtrlTbl(CON_KDAY_PA,0))+1,now),"yyyy/mm/dd")
		case "2"
			xSettei="日付指定"
			xSyosai=apstrInputCtrlTbl(CON_KDATE_PA,0)
			xPANextDay=Format(Dateadd("d",1,apstrInputCtrlTbl(CON_KDATE_PA,0)),"yyyy/mm/dd")
		case else
			xSettei="勤怠締日"
			xSyosai="&nbsp;"
		end select
		%>
		<tr id="divInputCtrlListRow2_0">
			<!-- PA -->
			<td class="cell_field cell_center sub_cell_header3" nowrap>PA</td>
			<!--設定-->
			<td class="cell_field cell_center sub_cell_header3" nowrap><%=xSettei%></td>
			<!--設定詳細-->
			<td class="cell_field sub_cell_header3" nowrap><%=xSyosai%></td>
			<td class="cell_field sub_cell_header3" nowrap>&nbsp;</td>
		</tr>
	<%
	End If
	
	If( ( CStr(Request("hidTenpoCd")) <> "0" AND CStr(Request("hidTenpoCd")) <> "" ) Or CStr(Request("hidTenpoShiborikomiFlg")) = "0")Then
		for xIdx =0 to ubound(apstrInputCtrlTbl,2)
			' 締日が月末ならば
			if apstrInputCtrlTbl(CON_SHIME,xIdx)="99" then
				xShime="月末"
			else
				xShime=apstrInputCtrlTbl(CON_SHIME,xIdx)
			end if
			' PA締日が月末ならば
			If apstrInputCtrlTbl(CON_SHIME_PA, xIdx) = "99" Then
				xPAShime = "月末"
			Else
				xPAShime = apstrInputCtrlTbl(CON_SHIME_PA, xIdx)
			End If

			' 勤怠締年月度が設定されているならば
			if apstrInputCtrlTbl(CON_SHIMEDAY,xIdx)<>"" then
				' 月度初/月度末を求める
				Call csGetGetudoDate(apstrInputCtrlTbl(CON_SHIMEDAY,xIdx), apstrInputCtrlTbl(CON_SHIME,xIdx), apstrInputCtrlTbl(CON_GETUDOFLG,xIdx), xStartGetudo, xEndGetudo)

				' 取得した月度末の翌日を締日に設定
				xShimeNextDay = Format(DateAdd("d", 1, xEndGetudo), "yyyy/mm/dd")
			else
				xShimeNextDay=""
			end if
			' PA勤怠締年月度が設定されているならば
			if apstrInputCtrlTbl(CON_SHIMEDAY_PA,xIdx)<>"" then
				' 月度初/月度末を求める
				Call csGetGetudoDate(apstrInputCtrlTbl(CON_SHIMEDAY_PA,xIdx), apstrInputCtrlTbl(CON_SHIME_PA,xIdx), apstrInputCtrlTbl(CON_GETUDOFLG_PA,xIdx), xStartGetudo, xEndGetudo)

				' 取得した月度末の翌日を締日に設定
				xPAShimeNextDay = Format(DateAdd("d", 1, xEndGetudo), "yyyy/mm/dd")
			else
				xPAShimeNextDay=""
			end if

			' 社員に対して区分から制御方法を設定
			select case apstrInputCtrlTbl(CON_KBN,xIdx)
			case "0"
				xSettei="勤怠締日"
				xSyosai="&nbsp;"

				if xShimeNextDay="" then
					xOkDay="&nbsp;"
				else
					xOkDay=xShimeNextDay & " 以降"
				end if
			case "1"
				xSettei="日数指定"
				xSyosai=apstrInputCtrlTbl(CON_DAY,xIdx) & "日"
				xOkDay=Format(Dateadd("d",-1*CLng(apstrInputCtrlTbl(CON_DAY,xIdx))+1,now),"yyyy/mm/dd")

				if xOkDay<xShimeNextDay then
					xOkDay = xShimeNextDay
				end if
				xOkDay = xOkDay + " 以降"
			case "2"
				xSettei="日付指定"
				xSyosai=apstrInputCtrlTbl(CON_DATE,xIdx)
				xOkDay=Format(Dateadd("d",1,apstrInputCtrlTbl(CON_DATE,xIdx)),"yyyy/mm/dd")

				if xOkDay<xShimeNextDay then
					xOkDay = xShimeNextDay
				end if
				xOkDay = xOkDay + " 以降"
			case else
				xSettei="&nbsp;"
				xSyosai="&nbsp;"
				xOkDay=xNextDay

				if xOkDay<xShimeNextDay then
					xOkDay = xShimeNextDay
				end if
				if xOkDay = "" then
					xOkDay = "&nbsp;"
				else
					xOkDay = xOkDay + " 以降"
				end if
			end select

			' PAに対して区分から制御方法を設定
			Select Case apstrInputCtrlTbl(CON_KBN_PA, xIdx)
				Case "0"
					xPASettei="勤怠締日"
					xPASyosai="&nbsp;"
				
					If xPAShimeNextDay = "" Then
						xPAOkDay = "&nbsp;"
					Else
						xPAOkDay = xPAShimeNextDay & " 以降"
					End If
				Case "1"
					xPASettei = "日数指定"
					xPASyosai = apstrInputCtrlTbl(CON_DAY_PA, xIdx) & "日"
					xPAOkDay = Format(DateAdd("d", -1*CLng(apstrInputCtrlTbl(CON_DAY_PA, xIdx))+1, now), "yyyy/mm/dd")

					if xPAOkDay < xPAShimeNextDay then
						xPAOkDay = xPAShimeNextDay
					end if
					xPAOkDay = xPAOkDay + " 以降"
				Case "2"
					xPASettei = "日付指定"
					xPASyosai = apstrInputCtrlTbl(CON_DATE_PA, xIdx)
					xPAOkDay = Format(DateAdd("d", 1, apstrInputCtrlTbl(CON_DATE_PA, xIdx)), "yyyy/mm/dd")

					if xPAOkDay<xPAShimeNextDay then
						xPAOkDay = xPAShimeNextDay
					end if
					xPAOkDay = xPAOkDay + " 以降"
				Case Else
					xPASettei = "&nbsp;"
					xPASyosai = "&nbsp;"
					xPAOkDay = xPANextDay

					if xPAOkDay<xPAShimeNextDay then
						xPAOkDay = xPAShimeNextDay
					end if
					if xPAOkDay = "" then
						xPAOkDay = "&nbsp;"
					else
						xPAOkDay = xPAOkDay + " 以降"
					end if
			End Select
		%>
		<tr id="divInputCtrlListRow1_<%= xIdx +1 %>">
			<!--店舗CD-->
			<td class="cell_field cell_right" nowrap  rowspan="2"><%= apstrInputCtrlTbl(CON_TENPOCD,xIdx) %></td>
			<!--店舗名-->
			<td class="cell_field" nowrap rowspan="2">
				<span class="forLinkText" onclick="asjOpenCtrlSet('<%= agstrKigyoCd %>','<% = apstrInputCtrlTbl(CON_TENPOCD,xIdx) %>','<%= xIdx +1 %>');"><%= cfSetSpace(apstrInputCtrlTbl(CON_TENPONM,xIdx)) %></span>
			</td>
			<!--締日-->
			<td class="cell_field cell_center" nowrap><% = xShime %></td>
			<!-- 社員 -->
			<td class="cell_field cell_center" nowrap>社員</td>
			<!--制御方法 -->
			<td class="cell_field cell_center" nowrap><%=xSettei%></td>
			<!--詳細設定-->
			<td class="cell_field" nowrap><%=xSyosai%></td>
			<!--制御日付-->
			<td class="cell_field" nowrap><%=xOkDay%></td>
		</tr>
		<tr id="divInputCtrlListRow2_<%= xIdx +1 %>">
			<!--締日-->
			<td class="cell_field cell_center" nowrap><% = xPAShime %></td>
			<!-- PA -->
			<td class="cell_field cell_center" nowrap>PA</td>
			<!--制御方法 -->
			<td class="cell_field cell_center" nowrap><%=xPASettei%></td>
			<!--詳細設定-->
			<td class="cell_field" nowrap><%=xPASyosai%></td>
			<!--制御日付-->
			<td class="cell_field" nowrap><%=xPAOkDay%></td>
		</tr>
		<% next 
	End If
	
	'--- 共通hidden項目
%>	<input type="hidden" id="hidReturnCode" value="<%= apintErrorCd %>">

	</table>

	<%'Ajax待ち画像%>
	<div id="idAjaxWaitGif_inputCtrl_list" style="position:absolute; top:400px; left:450px; display:none;">
		<table class="tbl_radius tbl_border" align="center">
		<tr><td style="padding:10px; background: white;">
			<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
		</td></tr>
		</table>
	</div>
	
	</div>
<%
End Sub
%>

<%
Function afGetMeisaiInputCtrlList_save()
'************************************************************************
'*	関数名			: Function afGetMeisaiInputCtrlList_save
'*	機能概要		: 更新後の明細リスト表示用データ取得処理
'*	引数			: なし
'*	戻り値			: True:正常時、False:異常時
'*	備考			: 
'*	更新履歴		: Rev 11.12.14 新規作成 by 高木
'*	　　　　　　	: Rev 15.11.10 No.15_053 勤怠強制更新対応 by 福岡
'************************************************************************
Dim xResult

	afGetMeisaiInputCtrlList_save = False
	
	If agblnDummyMode Then
		'ダミーデータ
		rListCnt = 0
		Erase rListTbl
		afGetMeisaiInputCtrlList_save = True
		Exit Function
	End If
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " M_店舗.店舗CD, M_店舗.店舗名称, "
	xStr = xStr & " '企業基本設定', "
	xStr = xStr & " M_勤怠基本.締日, M_勤怠基本.締日PA, "
	xStr = xStr & " M_勤怠基本.月度ﾌﾗｸﾞ, M_勤怠基本.月度ﾌﾗｸﾞPA, "
	xStr = xStr & " WM_社員勤怠ｺﾝﾄﾛｰﾙ.区分, WM_社員勤怠ｺﾝﾄﾛｰﾙ.日数, WM_社員勤怠ｺﾝﾄﾛｰﾙ.日付, "
	xStr = xStr & " WM_PA勤怠ｺﾝﾄﾛｰﾙ.区分, WM_PA勤怠ｺﾝﾄﾛｰﾙ.日数, WM_PA勤怠ｺﾝﾄﾛｰﾙ.日付, "
	xStr = xStr & " B_勤怠締F.締年月度, B_勤怠締F.締年月度PA, "
	xStr = xStr & " WK_社員勤怠ｺﾝﾄﾛｰﾙ.区分, WK_社員勤怠ｺﾝﾄﾛｰﾙ.日数, WK_社員勤怠ｺﾝﾄﾛｰﾙ.日付, "
	xStr = xStr & " WK_PA勤怠ｺﾝﾄﾛｰﾙ.区分, WK_PA勤怠ｺﾝﾄﾛｰﾙ.日数, WK_PA勤怠ｺﾝﾄﾛｰﾙ.日付  "
	xStr = xStr & " FROM M_勤怠基本 "
	'--- JOIN
	xStr = xStr & " LEFT JOIN M_店舗 ON M_勤怠基本.企業CD = M_店舗.企業CD "
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE PA識別ﾌﾗｸﾞ = 0) AS WM_社員勤怠ｺﾝﾄﾛｰﾙ ON "
	xStr = xStr & " WM_社員勤怠ｺﾝﾄﾛｰﾙ.企業CD = M_店舗.企業CD "
	xStr = xStr & " AND WM_社員勤怠ｺﾝﾄﾛｰﾙ.店舗CD = M_店舗.店舗CD "
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE PA識別ﾌﾗｸﾞ = 1) AS WM_PA勤怠ｺﾝﾄﾛｰﾙ ON "
	xStr = xStr & " WM_PA勤怠ｺﾝﾄﾛｰﾙ.企業CD = M_店舗.企業CD "
	xStr = xStr & " AND WM_PA勤怠ｺﾝﾄﾛｰﾙ.店舗CD = M_店舗.店舗CD "
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 店舗CD = 0 AND PA識別ﾌﾗｸﾞ = 0) AS WK_社員勤怠ｺﾝﾄﾛｰﾙ ON "
	xStr = xStr & " M_勤怠基本.企業CD = WK_社員勤怠ｺﾝﾄﾛｰﾙ.企業CD "
	xStr = xStr & " LEFT JOIN (SELECT * FROM M_勤怠ｺﾝﾄﾛｰﾙ WHERE 店舗CD = 0 AND PA識別ﾌﾗｸﾞ = 1) AS WK_PA勤怠ｺﾝﾄﾛｰﾙ ON "
	xStr = xStr & " M_勤怠基本.企業CD = WK_PA勤怠ｺﾝﾄﾛｰﾙ.企業CD "
	xStr = xStr & " LEFT JOIN B_勤怠締F ON M_勤怠基本.企業CD = B_勤怠締F.企業CD "
	xStr = xStr & " AND B_勤怠締F.店舗CD = 0 "
	'--- 閉店店舗対応
	xStr = xStr & " INNER JOIN"
	xStr = xStr & "       (" & cfGetSelectedTenpoSubQuery(apintFcKbn, agstrKigyoCd, agstrUserId, apintTenpoKbn, apstrKitenbi, agstrKigyoCd, 0)
	xStr = xStr & "       ) WK_企業"
	xStr = xStr & "    ON M_勤怠基本.企業CD = WK_企業.企業CD"
	xStr = xStr & "   AND M_店舗.店舗CD = WK_企業.店舗CD"
	'--- WHERE
	xStr = xStr & " WHERE M_勤怠基本.企業CD = " & agstrKigyoCd
	If( CStr(Request("hidTenpoShiborikomiFlg")) = "1" AND CStr(Request("hidTenpoCd")) <> "0" AND CStr(Request("hidTenpoCd")) <> "")Then
		xStr = xStr & "  AND M_店舗.店舗CD = " & agstrTenpoCd
	End If
	xStr = xStr & " ORDER BY M_店舗.店舗CD "
	Call asOutputDebugModeSqlLogTxt("afGetMeisaiInputCtrlList_save(config_inputctrl_list.asp)")
	
	'検索データの取得
    xResult = cfSelectPageData_CPT(xStr, Nothing, apintKensakuHoko, apintHyojiKensu, apintRcdNum, aplngInputCtrlCnt, apstrInputCtrlTbl, "afGetMeisaiInputCtrlList_save(config_inputctrl_set_save.asp)", P_CON_LOG_NAME, agblnDegugMode)
    Select Case xResult
    Case BUTTON_NONE, BUTTON_BACK, BUTTON_BOTH, BUTTON_NEXT
    Case SQL_DATA_NONE
		aplngInputCtrlCnt = 0
		Erase apstrInputCtrlTbl
    Case SQL_DATA_DEL
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResult) Then
    		agstrMessage = MSG_ERR001
        Else
    		agstrMessage = MSG_ERR057
        End If
        Exit Function
    End Select

	afGetMeisaiInputCtrlList_save = True
	
End Function
%>

<%
Sub asReturnErrorHtml_inputCtrl(xReturnCode)
'************************************************************************
'*  関数名　　		: Sub asReturnErrorHtml_inputCtrl() 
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
