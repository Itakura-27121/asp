<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名　　　: kekka.asp
'*  版数　　　　: 001
'*  機能概要　　: 処理結果メッセージを表示
'*  備考　　　　:
'*  更新履歴　　: 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
'*  更新履歴　　: Rev 12.10.9 掲示板メール送信機能対応 by 神田
'*  更新履歴　　: Rev 13.2.22 PROCIDの値をSESSIONを使わずhiddenで対応 by 渡邉
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../portal/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/include.asp"-->
<!--#INCLUDE FILE="../food/common/putlog.asp"-->
<!--#INCLUDE FILE="vbscript.asp"-->
<%
	'■ 変数宣言
	Dim apstrMsg
	Dim apstrtProcid			'PGIDを設定
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">

<%
	'PGIDを取得
	apstrtProcid	 = Request("hidProcid")			
%>
<%If (apstrtProcid = "bbs") Then%>
<TITLE>掲示板</TITLE>
<%Else%>
<TITLE>社内情報交換</TITLE>
<%End If%>
</HEAD>
<%
	'メイン処理
	Call asMain()
%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/08/31 Ver 001 版数を001とする by 鈴木
'************************************************************************
Dim xShiireEigyo
Dim xArray
Dim xIdx
	
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
	'エラー仕入先・営業所のチェック
	xShiireEigyo = ""
	If CStr(Trim(Request("resultShiireEigyoCsv"))) <> "" Then
		xArray = Split(CStr(Trim(Request("resultShiireEigyoCsv"))),",")
		For xIdx = 0 To Ubound(xArray)
			If xShiireEigyo <> "" Then
				xShiireEigyo = xShiireEigyo & "<br>"
			End If
			xShiireEigyo = xShiireEigyo & xArray(xIdx)
		Next
	End If
	
	'表示メッセージの設定
	Select Case CInt(Request("resultCd"))
		Case 1
			apstrMsg = "投稿が完了しました。"
		Case 2
			apstrMsg = "修正が完了しました。"
		Case 3
			apstrMsg = "削除が完了しました。"
		Case 12
			apstrMsg = "修正が完了しました。<BR>既に回答がある投稿先は削除されませんでした。"
		Case 30
			apstrMsg = "既に回答が投稿されているため削除できません。"
		Case 98
			apstrMsg = "他のユーザにより<BR>データが削除されています"
		Case 99
			apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください。"
	End Select

	If xShiireEigyo <> "" Then
		apstrMsg = apstrMsg & "<br><br>"
		apstrMsg = apstrMsg & "仕入先への投稿内容がメール送信されませんでした。<br>"
		apstrMsg = apstrMsg & "投稿内容が正しくメール送信されなかった仕入先があります。<br>"
		apstrMsg = apstrMsg & "<table><tr><td align='left'><font color='red'><strong>"
		apstrMsg = apstrMsg & xShiireEigyo
		apstrMsg = apstrMsg & "</strong></font></td></tr></table>"
	End If

	'HTML作成
%>
<BODY style="margin:0px;">
<TABLE cellspacing="0" cellpadding="0" border="0">
<%'******** ヘッダ画像 ********%>
<TR>
	<TD>
		<IMG src="../Image/header/ALL-TK.gif" WIDTH="776" HEIGHT="55">
	</TD>
</TR>
<TR>
	<TD style="height:10px;"></TD>
</TR>
<%'******** Topボタン ********%>
<TR>
	<TD align="left">
		<TABLE width="750" border="0" cellspacing="0" cellpadding="0"> 
		<TR>
			<TD width="15%" align="center"> 
				<FORM action="../portal/default.asp" method="post">
					<INPUT type="image" src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27">
				</FORM>
			</TD>
			<TD width="85%">
			</TD>
		</TR>
		</TABLE>
	</TD>
</TR>
<%'******** 表示メッセージ ********%>
<TR>
	<TD align="center">
		<FONT color="red"><STRONG>
			<%= apstrMsg%>
		</STRONG></FONT>
	</TD>
</TR>
<TR>
	<TD style="height:10px;"></TD>
</TR>
<%'******** 一覧へボタン ********%>
<TR>
	<TD align="center">
		<%If (apstrtProcid = "bbs") Then%>
		<FORM action="default.asp" method="post">
		<%Else%>
		<FORM action="default_intra.asp" method="post">
		<%End If%>
			<INPUT type="image" src="../Image/button/back.gif" name="OK" border="0" WIDTH="85" HEIGHT="27">
			<%'======== 隠し項目(前画面の検索条件) ========%>
			<INPUT type="hidden" name="hidDispMode" value="2">
			<%Call asAddHiddenSearchItem()%>
		</FORM>
	</TD>
</TR>
</TABLE>
</BODY>
</HTML>

<%
End Sub
%>


