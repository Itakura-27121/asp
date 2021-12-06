<!-- koushin_hasu.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<% 
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"
Response.Clear()

'************************************************************************
'*  ファイル名  : koushin_hasu.asp
'*  機能概要    : 登録画面
'*  備考        :
'*  更新履歴    : Rev11.10.24 新規作成 by 高木
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No31 by 吉村
'************************************************************************

'************************************************************************
' ■定数定義 
'************************************************************************
'--- 端数桁数
Const P_CON_HASUKETA_1	= "１円"
Const P_CON_HASUKETA_2	= "小数点第１位"
Const P_CON_HASUKETA_3	= "小数点第２位"
'--- 端数処理区分
Const P_CON_HASUKBN_1	= "切捨て"
Const P_CON_HASUKBN_2	= "四捨五入"
Const P_CON_HASUKBN_3	= "切上げ"

Const P_CON_PHASE_DISPLAY	= 0	'--- 登録画面表示
CONST P_CON_PHASE_INSERT	= 1 '--- 登録処理
CONST P_CON_PHASE_UPDATE	= 2 '--- 更新処理
CONST P_CON_PHASE_DELETE	= 3 '--- 削除処理
CONST P_CON_PHASE_SELECT	= 4 '--- 検索処理

CONST P_CON_INS_UPD_DEL = 1 '登録・更新・削除

'************************************************************************
' ■変数宣言 
'************************************************************************
Dim apstrPGID				'--- プログラムID

Dim apintPhase				'--- ﾌｪｰｽﾞ
Dim apintDispMode			'--- 画面ﾓｰﾄﾞ（0：価格設定、1：端数設定）
Dim apintSetteiFlg			'--- 設定単位（1:FC単位、2:店舗単位、3:企業単位）

Dim apstrSysDate

Dim apstrKigyoCd            '--- 企業CD
Dim apstrFCOwnerCd          '--- FCｵｰﾅｰ企業CD
Dim apstrDispTaniNm			'--- 更新部表示名称

Dim apintRowIndex			'--- 選択行のindex

'--- 端数登録用
Dim apstrTargetNm			'--- FCｵｰﾅｰ企業名/店舗名/企業名
Dim apintHasuKeta			'--- 端数桁数
Dim apintHasuKbn			'--- 端数処理区分

Dim apintErrorCd			'--- ｴﾗｰｺｰﾄﾞ
apintErrorCd = 0

	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End()
	End If
	
	
	' ﾒｲﾝ処理
	Call asMain
	
	Select Case Cint(apintPhase)
		Case P_CON_PHASE_UPDATE
		    If Not afUpdate() Then
				Call asReturnErrorHtml_Hasu(-99)
			End If
		Case P_CON_PHASE_DELETE
		    If Not afDelete() Then
				Call asReturnErrorHtml_Hasu(-99)
		    End If
	End Select
	
	'--- ﾃﾞｰﾀ更新分を反映
	call asMakehtml_Touroku_Hasu
	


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
	apstrPGID		= SESSION("PROCID")
	apstrSysDate    = cfSetDatetime()	'--- システム日付
	apintPhase		= Request("hidPhase")
	if apintPhase = "" then apintPhase = P_CON_PHASE_DISPLAY end if
	apintDispMode	= Request("hidDispMode")
	apintSetteiFlg	= Request("hidSetteiTaniFlg")
	apstrKigyoCd	= Request("hidKigyoCd")
	apstrFCOwnerCd	= Request("hidFCOwnerCd")
	apintRowIndex	= Request("hidRowIndex")
	apstrTargetNm	= objBASP.Base64(Trim(CStr(Request("hidName"))), 5)
	apintHasuKeta	= Request("hidHasuKeta")
	apintHasuKbn	= Request("hidHasuKbn")
	Set objBASP = Nothing
	
End Sub
%>

<%
Function afUpdate()
'************************************************************************
'*	関数名	  : afUpdate
'*	機能概要  : 更新処理（登録）
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.10.13 新規作成 by 高木
'************************************************************************
	Dim xSql
	Dim xCnt

On Error Resume Next

	afUpdate = False
	
	'-------------------------------------------
	' DB接続
	'-------------------------------------------
	If Not cfConnectDatabase Then
		Call csOutputLogTxt(Err.number, "afUpdate(koushin_hasu.asp):" & Err.Description, "Error", SESSION("PROCID"))
		Exit Function
	End If
	
	
    'トランザクション開始
    objConn.BeginTrans
	
	
	'-------------------------------------------
	' データ削除
	'-------------------------------------------
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_店舗仕入単価端数設定"
	xSql = xSql & " WHERE 企業CD = " & apstrKigyoCd
	xSql = xSql & "   AND FCｵｰﾅｰ企業CD = " & apstrFCOwnerCd
	'SQL実行
    objConn.Execute xSql, xCnt
    If err <> 0 Then
		Call csOutputLogTxt(Err.Number, "afUpdate(koushin_hasu.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		'ロールバック
		objConn.RollbackTrans
		'L_ログ
		Call csInsLog(P_CON_INS_UPD_DEL, xSql, xCnt, Err.Number, Err.Description, False)
    	'DB切断
		Call cfCloseDatabase
		Exit Function
	End If
	'L_ログ
	Call csInsLog(P_CON_INS_UPD_DEL, xSql, xCnt, Err.Number, Err.Description, False)
	
    
	'-------------------------------------------
	' データ登録
	'-------------------------------------------
	xSql = ""
 	xSql = xSql & " INSERT INTO M_店舗仕入単価端数設定"
	xSql = xSql & " ("
	xSql = xSql & "     企業CD"
	xSql = xSql & "     ,FCｵｰﾅｰ企業CD"
	xSql = xSql & "     ,端数桁数"
	xSql = xSql & "     ,端数処理区分"
	xSql = xSql & "     ,ﾕｰｻﾞID"
	xSql = xSql & "     ,更新日付"
	xSql = xSql & " )"
	xSql = xSql & " VALUES"
 	xSql = xSql & " (   " &  apstrKigyoCd
	xSql = xSql & "     ," & apstrFCOwnerCd
	xSql = xSql & "     ," & apintHasuKeta
	xSql = xSql & "     ," & apintHasuKbn
	xSql = xSql & "     ,'" & Session("LogonID") & "'"
	xSql = xSql & "     ,'" & cfSetDatetime() & "'"
	xSql = xSql & " )"
	'SQL実行
    objConn.Execute xSql, xCnt
    If err <> 0 Then
		Call csOutputLogTxt(Err.Number, "afUpdate(koushin_hasu.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		'ロールバック
		objConn.RollbackTrans
		'L_ログ
		Call csInsLog(P_CON_INS_UPD_DEL, xSql, xCnt, Err.Number, Err.Description, False)
    	'DB切断
		Call cfCloseDatabase
		Exit Function
	End If	
	'L_ログ
	Call csInsLog(P_CON_INS_UPD_DEL, xSql, xCnt, Err.Number, Err.Description, False)
	
		
    'コミット
	objConn.CommitTrans
	
	
	'-------------------------------------------
	' DB切断
	'-------------------------------------------
	Call cfCloseDatabase
	
	'正常終了
	afUpdate = True
	
End Function
%>

<%
Function afDelete()
'************************************************************************
'*	関数名	  : afDelete
'*	機能概要  : 削除処理
'*	引数	  : 無し
'*	備考	  :
'*	更新履歴  : Rev11.10.13 新規作成 by 高木
'************************************************************************
    Dim xSql
    Dim xCnt
    
On Error Resume Next
	
	afDelete = False
	
	'-------------------------------------------
	' DB接続
	'-------------------------------------------
	If Not cfConnectDatabase Then
		Call csOutputLogTxt(Err.number, "afDelete(koushin_hasu.asp):" & Err.Description, "Error", SESSION("PROCID"))
		Exit Function
	End If

	'-------------------------------------------
	' データ削除
	'-------------------------------------------
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_店舗仕入単価端数設定"
	xSql = xSql & " WHERE 企業CD = " & apstrKigyoCd
	xSql = xSql & "   AND FCｵｰﾅｰ企業CD = " & apstrFCOwnerCd
	'SQL実行
    objConn.Execute xSql, xCnt
    If err <> 0 Then
		Call csOutputLogTxt(Err.Number, "afDelete(koushin_hasu.asp):" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		'L_ログ
		Call csInsLog(P_CON_INS_UPD_DEL, xSql, xCnt, Err.Number, Err.Description, False)
    	'DB切断
		Call cfCloseDatabase
		Exit Function
	End If
	'L_ログ
	Call csInsLog(P_CON_INS_UPD_DEL, xSql, xCnt, Err.Number, Err.Description, False)
	
	
	'-------------------------------------------
	' DB切断
	'-------------------------------------------
	Call cfCloseDatabase
	
	afDelete = True
	
End Function
%>


<%
Function afGetKigyoNm(rKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetKigyoNm() 
'*  機能概要　: 企業名取得（ﾛｸﾞｲﾝ、FCｵｰﾅｰ）
'*  引数　　　: 企業Cd
'*  備考　　　:
'*  更新履歴　: Rev 11.10.24 新規作成 by 高木
'************************************************************************
	Dim xSql
	Dim	xResult
	
On Error Resume Next
	
	'初期化
	afGetKigyoNm = False
	
	xSql = "SELECT 企業略称 FROM M_企業 WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & rKigyoCd & " "
	
	'SQL実行
	xResult = cfGetSearchData(xSql, apstrDispTaniNm, true)
	
	If xResult <> 0 Then
		Call csOutputLogTxt(Err.Number, "afGetKigyoNm(koushin_hasu.asp)" & Err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
		apintErrorCd = 98
	else
		apintErrorCd = 0
	End If

	afGetKigyoNm = True
End Function
%>

<%
Sub asMakehtml_Touroku_Hasu()
'************************************************************************
'*  関数名      : asMakehtml_Touroku_Hasu 
'*  機能概要    : Html作成（端数登録）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.10.7 新規作成 by 高木
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No31 by 吉村
'************************************************************************
	Dim xKigyoCd
	Dim xSetteiNm
	Dim xHasuKeta
	Dim xHasuKbn
	Dim xBGColor    '--- 明細背景色
	Dim xIdx		'--- ﾙｰﾌﾟｶｳﾝﾀ
	Dim xIdx2		'--- ﾙｰﾌﾟｶｳﾝﾀ2		
	Dim xHref
	Dim xItems

	
	select case apintSetteiFlg
	case 1
		xSetteiNm = "FCｵｰﾅｰ"
		xKigyoCd  = apstrFCOwnerCd
	case 3
		xSetteiNm = "企業"
		xKigyoCd  = apstrKigyoCd
	end select
	
	'--- 企業名称取得（画面表示、リンク用）
	Call afGetKigyoNm(xKigyoCd)
	
	'--- 端数桁数
	select case apintHasuKeta
	case 1
		xHasuKeta = P_CON_HASUKETA_1
	case 2
		xHasuKeta = P_CON_HASUKETA_2
	case 3
		xHasuKeta = P_CON_HASUKETA_3
	end select
		
	'--- 端数処理区分	
	select case apintHasuKbn
	case 1
		xHasuKbn = P_CON_HASUKBN_1
	case 2
		xHasuKbn = P_CON_HASUKBN_2
	case 3
		xHasuKbn = P_CON_HASUKBN_3
	end select
		

	'■ﾘﾝｸ用の引継ぎﾃﾞｰﾀ作成
	xItems = ""
	xItems = xItems & "'"	& apintDispMode			'--- 
	xItems = xItems & "','"	& apintSetteiFlg		'--- 
	xItems = xItems & "','" & apstrKigyoCd			'--- 企業ｺｰﾄﾞ
	xItems = xItems & "','" & apstrFCOwnerCd		'--- FCｵｰﾅｰ企業ｺｰﾄﾞ
	xItems = xItems & "','" & apstrDispTaniNm		'--- 企業略称
	xItems = xItems & "','" & apintRowIndex			'--- ﾃﾞｰﾀ行Index
	xItems = xItems & "'"
		
%>	
<table class="nodisp">
<tr>
	<td class="cell_field cell_center <%=xBGColor%>"><%= xSetteiNm %></td>
	<td class="cell_field cell_left <%=xBGColor%>"><span class="forLinkText" onclick="asjOpenTouroku_Hasu(<% = xItems %>);"><%= apstrDispTaniNm %></span></td>
	<td class="cell_field cell_center <%=xBGColor%>"><%= xHasuKeta %></td>
	<td class="cell_field cell_center <%=xBGColor%>"><%= xHasuKbn %></td>

	<input type="hidden" id="hidReturnCode" value="<%= apintErrorCd %>">
</tr>
</table>
<%
End Sub
%>

<%
Sub asReturnErrorHtml_Hasu(xReturnCode)
'************************************************************************
'*  関数名　　: Sub asReturnErrorHtml_Hasu() 
'*  機能概要　: 呼び出し元にコードを返却する
'*  引数　　　: xReturnCode：返却コード
'*  備考　　　: 
'*  更新履歴　: Rev11.10.31 新規作成 by 高木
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