<!-- commontset_ctrl.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->

<!--#INCLUDE FILE="../thr350/common_vbs.asp"-->
<!--#INCLUDE FILE="../thr350/commentset_js.asp"-->
<% 
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: commontset_ctrl.asp
'*	機能概要	: 備考入力画面の処理
'*	備考		: 
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
'■変数宣言
Dim apintPhase			'--- 処理ﾌｪｰｽﾞ
Dim apstrLinkItems		'--- 引継ぎ項目格納変数
Dim aparrLinkItems		'--- 引継ぎ項目格納配列
Dim apintDataFlg		'--- 備考ﾃﾞｰﾀの有無ﾌﾗｸﾞ
Dim apstrComment		'--- 備考ﾃﾞｰﾀ
Dim apstrCommentRep		'--- 備考ﾃﾞｰﾀ（改行コード変換）
Dim apintRowIndex		'--- 選択行のindex


	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End()
	End If
	
	'/----------
	'　ﾒｲﾝ処理
	'-----------/
	call asMain_Comment
		
	select case Cint(apintPhase)
	case P_CON_PHASE_UPDATE_COM, P_CON_PHASE_DELETE_COM
		
		'--- ﾃﾞｰﾀ更新処理
		If Not afUpdateComment() Then
			Call asReturnErrorHtml(-99)
			Response.End()
		End If
	
		'--- ﾃﾞｰﾀ更新分を一覧画面に反映
		call asCreateHtml_parts_comment
		
	case else
	
		'--- ﾃﾞｰﾀ取得
		If Not afGetComment() Then
''			Call asMake_MessageHtml(apstrMessage)
''			Response.End()
		End If

		'--- メイン用のASPファイルをインクルード
%>		<!--#INCLUDE FILE="../thr350/commentset_view.asp"-->
	
<%		'--- 個別JavaScript関数呼出
		call asCreateJavascript_Comment()
	
	end select
%>

<%	
Sub asMain_Comment()
'************************************************************************
'*  関数名		: Sub asMain() 
'*	機能概要	: ﾒｲﾝ処理
'*	備考		: 
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
Dim objBASP
Dim xIdx
Dim xArray
Dim xArray2

	'----------------------------------------------
	'　引継ぎ項目値の取得、初期値設定など
	'----------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	
	apstrID			= Trim(Cstr(Session("PROCID")))
	apintPhase		= Request("hidPhase")
	apstrLinkItems	= Request("hidLinkItems")
	apintRowIndex	= Request("hidRowIndex")
	apstrComment	= objBASP.Base64(Trim(CStr(Request("hidComment"))), 5)

	aparrLinkItems = split(apstrLinkItems, ",")

	Set objBASP = Nothing
		
End Sub
%>

<%
Function afGetComment()
'************************************************************************
'*  関数名		: afGetComment
'*  機能概要	: 画面表示用データ取得
'*  引数		: なし
'*  戻り値		: True:成功、False:失敗
'*  備考		:
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xResult

	afGetComment = false
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "		備考"
	xSql = xSql & " FROM"
	xSql = xSql & "		SVH_発注書"
	xSql = xSql & " WHERE"
	xSql = xSql & "			SESSIONID = '" & aparrLinkItems(0) & "'"
	xSql = xSql & "		AND 作成日時 = '" & aparrLinkItems(1) & "'"
	xSql = xSql & "		AND 仕入先CD = " & aparrLinkItems(2)
	xSql = xSql & "		AND 企業CD = " & aparrLinkItems(3)
	xSql = xSql & "		AND 店舗CD = " & aparrLinkItems(4)
	xSql = xSql & "		AND 部門CD = " & aparrLinkItems(5)
	xSql = xSql & "		AND 納品日 = '" & aparrLinkItems(6) & "'"
	xSql = xSql & "		AND 配送パターンCD = " & aparrLinkItems(7)
	xSql = xSql & "		AND 本部配送部門CD = " & aparrLinkItems(8)
	Call asOutputDebugModeSqlLogTxt("afGetComment(commentset_ctrl.asp)",xSql)
	
	'検索データの取得
	Select Case cfGetSearchData(xSql, apstrComment, true)
	Case SQL_NG
		apstrMessage = MSG_ERR001
		apstrDetail = "afGetHiduke(commentset_ctrl.asp):" & err.Description & "【SQL】" & xStr
		Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
		Exit Function
	End Select
	
	afGetComment = True

End Function
%>

<%
Function afUpdateComment()
'************************************************************************
'*	関数名		: Function afUpdateComment
'*	機能概要	: データの更新
'*	引数		: なし
'*	戻り値		: True:正常時、False:異常時
'*	備考		: 
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
Dim xRecCnt
Dim xstrCommentDelBr
	
	afUpdateComment = False
		
'エラー時も次のステップへ進む
On Error Resume Next

	'--- 備考入力の改行コードを処理
	apstrCommentRep = Replace(apstrComment, vbCrLf, " '+ char(13) + char(10) +'")
	apstrCommentRep = Replace(apstrComment, vbCr, " '+ char(13) + char(10) +'")
	apstrCommentRep = Replace(apstrComment, vbLf, " '+ char(13) + char(10) +'")
	
	'--- 改行コードのみの場合の処理
	xstrCommentDelBr = Replace(apstrComment, vbCrLf, "")
	xstrCommentDelBr = Replace(apstrComment, vbCr, "")
	xstrCommentDelBr = Replace(apstrComment, vbLf, "")
	if Trim(xstrCommentDelBr) = "" then 
		apstrComment	= ""
		apstrCommentRep	= ""
	end if

	'DB接続
	If Not(cfConnectDatabase) Then
		apstrDetail = "afUpdateComment(commentset_ctrl.asp):" & err.Description
		Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
		Exit Function
	End If

	objConn.BeginTrans			'トランザクション
	
	'--- delete
	xSql = ""
	xSql = xSql & " DELETE FROM H_発注書コメント"
	xSql = xSql & " WHERE"
	xSql = xSql & "			仕入先CD = " & aparrLinkItems(2)
	xSql = xSql & "		AND 企業CD = " & aparrLinkItems(3)
	xSql = xSql & "		AND 店舗CD = " & aparrLinkItems(4)
	xSql = xSql & "		AND 部門CD = " & aparrLinkItems(5)
	xSql = xSql & "		AND 納品日 = '" & aparrLinkItems(6) & "'"
	xSql = xSql & "		AND 配送パターンCD = " & aparrLinkItems(7)
	xSql = xSql & "		AND 本部配送部門CD = " & aparrLinkItems(8)

	'--- SQL実行
	objConn.EXECUTE xSql, xRecCnt
		
	If err<>0 Then
		objConn.RollbackTrans
		apstrDetail = "afUpdateComment(commentset_ctrl.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	End If
	Call csInsLog(1, xSql, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)

	If Cint(apintPhase) = P_CON_PHASE_UPDATE_COM and Trim(apstrComment) <> "" Then

		'--- insert
		xSql = ""
		xSql = xSql & " INSERT INTO H_発注書コメント"
		xSql = xSql & " ("
		xSql = xSql & "		仕入先CD"
		xSql = xSql & "		,企業CD"
		xSql = xSql & "		,店舗CD"
		xSql = xSql & "		,部門CD"
		xSql = xSql & "		,納品日"
		xSql = xSql & "		,配送パターンCD"
		xSql = xSql & "		,備考"
		xSql = xSql & "		,本部配送部門CD"
		xSql = xSql & "		,ﾕｰｻﾞID"
		xSql = xSql & "		,更新日付"
		xSql = xSql & "	) VALUES ("
		xSql = xSql & " " & aparrLinkItems(2)
		xSql = xSql & " ," & aparrLinkItems(3)
		xSql = xSql & " ," & aparrLinkItems(4)
		xSql = xSql & " ," & aparrLinkItems(5)
		xSql = xSql & " ,'" & aparrLinkItems(6) & "'"
		xSql = xSql & " ," & aparrLinkItems(7)
		xSql = xSql & " ,'" & apstrCommentRep & "'"
		xSql = xSql & " ," & aparrLinkItems(8)
		xSql = xSql & " ,'" & CStr(Session("LogonID")) & "'"
		xSql = xSql & " ,'" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
		xSql = xSql & " )"
		Call asOutputDebugModeSqlLogTxt("afUpdateComment(commentset_ctrl.asp)",xSql)

		objConn.execute xSql, xRecCnt
		if err<>0 then
			objConn.RollbackTrans
			apstrDetail = "afUpdateComment(commentset_ctrl.asp):" & err.Description & "【SQL】" & xSql
			Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
			Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
			Exit Function
		end if
		Call csInsLog(1, xSql, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	else
		apstrComment	= ""
		apstrCommentRep	= ""
	end if

	'--- UPDATE(SVH_発注書)
	xSql = ""
	xSql = xSql & " UPDATE SVH_発注書 SET"
	xSql = xSql & "		備考 = '" & apstrCommentRep & "'"
	xSql = xSql & " WHERE"
	xSql = xSql & "			SESSIONID = '" & aparrLinkItems(0) & "'"
	xSql = xSql & "		AND 作成日時 = '" & aparrLinkItems(1) & "'"
	xSql = xSql & "		AND 仕入先CD = " & aparrLinkItems(2)
	xSql = xSql & "		AND 企業CD = " & aparrLinkItems(3)
	xSql = xSql & "		AND 店舗CD = " & aparrLinkItems(4)
	xSql = xSql & "		AND 部門CD = " & aparrLinkItems(5)
	xSql = xSql & "		AND 納品日 = '" & aparrLinkItems(6) & "'"
	xSql = xSql & "		AND 配送パターンCD = " & aparrLinkItems(7)
	xSql = xSql & "		AND 本部配送部門CD = " & aparrLinkItems(8)
	Call asOutputDebugModeSqlLogTxt("afUpdateComment(commentset_ctrl.asp)",xSql)

	objConn.execute xSql, xRecCnt
	if err<>0 then
		objConn.RollbackTrans
		apstrDetail = "afUpdateComment(commentset_ctrl.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", apstrID)
		Call csInsLog(1, xStr, 0, ERR.NUMBER, ERR.DESCRIPTION, False)
		Exit Function
	end if
	Call csInsLog(1, xSql, xRecCnt, ERR.NUMBER, ERR.DESCRIPTION, False)
	
	objConn.CommitTrans		'コミット
	
	'DB切断
	Call cfCloseDatabase

	afUpdateComment = true
	
End Function
%>

<%
Sub asCreateHtml_parts_comment()
'************************************************************************
'*  ファイル名	: asCreateHtml_parts_comment
'*	機能概要	: Html作成（備考入力部）
'*	備考		: 
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
'************************************************************************
	
	If Cint(apintPhase) = P_CON_PHASE_UPDATE_COM and Trim(apstrComment) <> "" Then
	%>
		<span class="forLinkText" onclick="asjOpenCommentSet('<%= apstrLinkItems %>','<%= apintRowIndex %>','1','<%'= apstrCommentRep %>');">
			<%= left(apstrComment, 20) %>
		</span>
	<%
	else
	%>	
		<img src="<% = G_CON_IMG_ICON_COMMENT %>" alt="備考入力"
		 onclick="asjOpenCommentSet('<%= apstrLinkItems %>','<%= apintRowIndex %>','0','');" class="img_button" />
	<%
	end if

	%>
	<div>
		<input type="hidden" id="hidReturnCode" value="0">
	</div>
<%
End Sub
%>

<%
Sub asReturnErrorHtml(xReturnCode)
'************************************************************************
'*  ファイル名	: asReturnErrorHtml
'*	機能概要	: 呼び出し元にコードを返却する
'*	引数		: xReturnCode：返却コード
'*	備考		: 
'*  更新履歴	: Rev 12.2.2 新規作成 by 高木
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
''		Response.End
	End If
End Sub
%>
