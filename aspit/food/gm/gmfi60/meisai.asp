<%@ Language=VBScript %>
<% option explicit%>
<%Response.Buffer = TRUE%>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : マスタ配信実行
'*  備考        :
'*  更新履歴    : 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'*              : Rev 12.12.14 マスタ配信処理の実行制御を追加 by 高木
'*              : Rev 22.1.4   No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
	
	Dim apstrSessionID		'ｾｯｼｮﾝID
	Dim apstrDateTime		'作成日時
	Dim apstrKigyoCd		'企業CD
	Dim apintPhase			'出力ﾌﾗｸﾞ(0:マスタ配信実行,9:結果画面表示)
	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script language="javascript">
<!--

// ｽﾃｰﾀｽｳｨﾝﾄﾞｳ表示
var subWin
function csOpenStatusWin(xSession,xCreDate,xCount,xExeData,xStyle) 
{
	var url
	var option
	var intLeft
	var intTop

	intLeft = (screen.width - 400) / 2;
	intTop = (screen.height - 100) / 2;
	if(intLeft<0) intLeft = 0;
	if(intTop<0) intTop = 0;
	
	url = '../../common/status.asp';
	url = url + '?int_SessionID=' + xSession + '&str_creDate=' + xCreDate + '&int_count=' + xCount + '&str_exe=' + xExeData + '&str_style=' + xStyle;
	url = url + '&str_msg=マスタ配信中です。しばらくお待ちください。'
	option = 'width=400,height=100,left=' + intLeft + ',top=' + intTop + ','
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

// ﾏｽﾀ配信ボタン使用可能に
function CommandRedrawOK()
{
	parent.fraCommand.imgMasterhaishin.removeAttribute("disabled");
	parent.fraCommand.imgMasterhaishin.src="../images/masterhaishin.gif";
}

// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	'主処理
	Call asMain
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'*			  : Rev 12.12.14 マスタ配信処理の実行制御を追加 by 高木
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub

	apstrKigyoCd   = Trim(CStr(Session("wk_ComCD")))	'企業CD
	apintPhase = CInt(Request("hidPhase"))				'出力ﾌﾗｸﾞ(0:ﾜｰｸﾃｰﾌﾞﾙ作成,1:ｱｸﾃｨﾌﾞﾚﾎﾟｰﾄ出力,999:ﾃﾞ-ﾀﾍﾞｰｽｴﾗｰ処理
	If apintPhase = 0 Then
		apstrSessionID = session.SessionID				'ｾｯｼｮﾝID
		apstrDateTime  = cfSetDatetime					'現在日時
	Else
		apstrSessionID = Request("hidSessionID")
		apstrDateTime  = Request("hidDateTime")
	End If
	
	'DB接続
	If Not cfConnectDatabase Then
		asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "asMain(meisai.asp):DB接続ｴﾗｰ(" & err.Description & ")", "Error","gmfi60")
		Exit Sub
	End If
	
	Select Case apintPhase
		'ﾏｽﾀ配信実行処理
		Case 0
			
			' 操作監視履歴に開始を記録
			If PG_KANSHI = "ON" Then
				Call cfSrchWriteLog(False, apstrDateTime)
			End If

			'■マスタ配信の処理ﾌﾗｸﾞを更新（マスタ配信可とする）
			If Not afUpdateFlg(0) Then 
				asDisplayMsg(99)
				Exit Sub
			End If

			'■マスタ配信実行可能か確認
			If Not afCheckExec() Then 
				Exit Sub
			End If
						
			'対象店舗をワークに登録
			If Not afInsertWork() Then 
				asDisplayMsg(99)
				Exit Sub
			End If
			
			'Exe起動でﾏｽﾀ配信実行
			Call asMasterHaishin()
						
		'処理終了
		Case Else
		
			'操作監視履歴(検索終了)
			If PG_KANSHI="ON" Then
				Call cfSrchWriteEndLog(False, apstrDateTime)
			End If
					
			Call asDisplayMsg(cint(request("hidMessageCd")))
			
			'■マスタ配信の処理ﾌﾗｸﾞを更新（マスタ配信可とする）
			If Not afUpdateFlg(1) Then 
''				asDisplayMsg(99)
				Exit Sub
			End If

	End Select
	
	'DB接続解除
	Call cfCloseDatabase
	
%>	
<body>
<form action="meisai.asp" method="POST" name="frmHaishin" target="_self" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="hidSessionID" value="<%= apstrSessionID%>">
	<input type="hidden" name="hidDateTime" value="<%= apstrDateTime%>">
	<input type="hidden" name="hidMessageCd" value="0">
</form>
</body>
<%	
	
End Sub
%>

<%
Function afUpdateFlg(vPhase)
'************************************************************************
'*  関数名　　: Function afUpdateFlg() 
'*  機能概要　: マスタ配信の実行制御ﾌﾗｸﾞ更新
'*  引数　　　: vPhase	：処理ﾌｪｰｽﾞ（0：配信実行前強制更新、1配信処理終了更新）
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 12.12.14 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xTenpoTbl
Dim xIdx

On Error Resume Next

	afUpdateFlg = False			
		
	objConn.BeginTrans
	
	xSql = ""
	xSql = xSql & " UPDATE WM_ﾏｽﾀ配信指示 "
	xSql = xSql & " SET "
	xSql = xSql & "   処理ﾌﾗｸﾞ = 0 "
	xSql = xSql & " WHERE "
	select case vPhase
	case 0
		'-- 今回実行時より４５分前のﾃﾞｰﾀで「処理ﾌﾗｸﾞ=1」となっているﾃﾞｰﾀは強制的に「処理ﾌﾗｸﾞ=0」とする
		xSql = xSql & "   作成日時 <= DATEADD(MINUTE, -45, '" & apstrDateTime & "') "
		xSql = xSql & "   AND 処理ﾌﾗｸﾞ <> 0 "
	case 1
		xSql = xSql & "   SESSIONID = '" & apstrSessionID & "'"
		xSql = xSql & "   AND 作成日時 = '" & apstrDateTime & "'"
	end select
	
	objConn.execute xSql
		
	if err<>0 then
		call csOutputLogTxt(Err.Number,"afUpdateFlg(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfi60")
		objConn.RollbackTrans
		exit function
	end if
	
    objConn.CommitTrans
	
	afUpdateFlg = True

End Function
%>

<%
Function afCheckExec()
'************************************************************************
'*  関数名　　: Function afCheckExec() 
'*  機能概要　: マスタ配信実行可能か確認
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴  : Rev 12.12.14 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xTemp()
Dim xCnt

On Error Resume Next

	afCheckExec = False

	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "   処理ﾌﾗｸﾞ "
	xSql = xSql & " FROM "
	xSql = xSql & "   WM_ﾏｽﾀ配信指示 "
	xSql = xSql & " WHERE "
	xSql = xSql & "   処理ﾌﾗｸﾞ = 1 "

	select case cfMkArraySearchData(xSql,xCnt,xTemp,false)
	case SQL_NG
		call csOutputLogTxt(err.number, "afCheckExec(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gmfi60")
		asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
		'-- 処理ﾌﾗｸﾞ=1のﾃﾞｰﾀが存在する場合、マスタ配信実行を中止
		asDisplayMsg(98)
		exit function
	end select
	
	afCheckExec = True

End Function
%>

<%
Function afInsertWork()
'************************************************************************
'*  関数名　　: Function afInsertWork() 
'*  機能概要　: 対象店舗をワークに登録
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　:
'*  更新履歴  : 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'*			  : Rev 12.12.14 マスタ配信処理の実行制御を追加 by 高木
'************************************************************************
Dim xSql
Dim xTenpoTbl
Dim xIdx

On Error Resume Next

	afInsertWork = False			
		
	'同ｷｰﾃﾞｰﾀの削除
	xSql = "DELETE FROM WM_ﾏｽﾀ配信指示 WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrDateTime & "'"
	objConn.execute xSql
	if err<>0 then
		call csOutputLogTxt(Err.Number,"afInsertWork(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfi60")
		exit function
	end if
	
	objConn.BeginTrans
	
	xTenpoTbl = Split(Request("selTenpoList"),", ")
	
	for xIdx = 0 to ubound(xTenpoTbl)
	
		xSql = "INSERT INTO WM_ﾏｽﾀ配信指示 ("
		xSql = xSql & "SESSIONID,作成日時,企業CD,店舗CD, 処理ﾌﾗｸﾞ"
		xSql = xSql & ") VALUES("
		xSql = xSql & " '" & apstrSessionID & "'"
		xSql = xSql & ",'" & apstrDateTime & "'"
		xSql = xSql & ","  & apstrKigyoCd
		xSql = xSql & ","  & xTenpoTbl(xIdx) 
		xSql = xSql & ", 1"
		xSql = xSql & ")"
		
		objConn.execute xSql
		
		if err<>0 then
			call csOutputLogTxt(Err.Number,"afInsertWork(meisai.asp):" & Err.Description & "【SQL】" & xSql, "Error", "gmfi60")
			objConn.RollbackTrans
			exit function
		end if
	next
	
    objConn.CommitTrans
	
	afInsertWork = True

End Function
%>

<%
Sub asMasterHaishin()
'************************************************************************
'*  関数名　　: Sub asMasterHaishin() 
'*  機能概要　: ワークテーブル作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: VB(gmpi40.exe)にて処理実行
'*  更新履歴  : 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'************************************************************************
	Dim xIdx
	Dim xEXE
	Dim xstrCommand

	xstrCommand = cstr(right("00000000000000000000" & apstrSessionID,20))		'ｾｯｼｮﾝID
	xstrCommand = xstrCommand & cstr(apstrDateTime)								'作成日時

	xEXE="gmpi60.exe " & xstrCommand
%>

<script language="JavaScript">
<!--
	csOpenStatusWin('<%=apstrSessionID%>','<%=apstrDateTime%>',5,'<%=xEXE%>','<%=Master_StyleSheet%>');
 -->
</script>
<%
End Sub
%>

<%
'************************************************************************
'*  関数名　　: csExecute(xFlg)
'*  機能概要　: バッチ終了後の処理
'*  引数　　　: xFlg 999:異常終了
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'************************************************************************
%>
<script language="JavaScript">
<!--
	function csExecute(xFlg){
		
		//PHASE指定（9：結果画面表示）
		document.frmHaishin.hidPhase.value="9";
		//表示メッセージ指定
		document.frmHaishin.hidMessageCd.value=xFlg

		document.frmHaishin.submit();
	}
-->
</script>


<%
Sub asDisplayMsg(vintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : vintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴 　 : 2012/11/15 Rev 12.11.15 新規作成 by 酒匂
'*				: Rev 12.12.14 マスタ配信処理の実行制御を追加 by 高木
'************************************************************************
	Dim xstrMsg
	
	Select Case vintMsgCd
		Case 98
			xstrMsg = "他のユーザーにより実行中です<br>時間をおいて再度実行してください"
		Case 99
			xstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		Case 100
			xstrMsg = "マスタ配信が終了しました"
		Case 998
			xstrMsg = "管理テーブルに対象データがありませんでした"
		Case 999
			xstrMsg = "マスタ配信が失敗しました"
	End Select
	
%>
<script language="javascript">
<!--
	// ﾏｽﾀ配信ボタン使用可能に
	CommandRedrawOK();
-->
</script>

<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = MASTER_StyleSheet  %>">
</head>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%= xstrMsg%></strong></font>
		</center>
		</td>
	</tr>
	</table>
</body>
<!-- Err.Number : <% =Err.Number %> -->
<!-- Err.Description : <% =Err.Description %> -->
</html>
<%
End Sub
%>	
