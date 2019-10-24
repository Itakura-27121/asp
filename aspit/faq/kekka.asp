<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ﾌｧｲﾙ名		: kekka.asp
'*  版数		: 001
'*  機能概要	: 処理結果メッセージを表示
'*  備考		:
'*  更新履歴	: 2009/08/31 Rev 9.8.31 新規作成 by 鈴木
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
<%
	'■ 変数宣言
	Dim apstrMsg
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = PORTAL_STYLESHEET %>">
<TITLE>FAQ</TITLE>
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
	
	'セッションチェック
	If Not cfPortalSessionChk Then Exit Sub
	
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
		Case 98
			apstrMsg = "他のユーザにより<BR>データが削除されています"
		Case 99
			apstrMsg = "処理がタイムアウトになりました<BR>時間をおいて再度実行してください。"
	End Select
	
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
				<FORM action="../portal/default.asp" method="post" id=form1 name=form1>
					<INPUT type="image" src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27" id=image1 name=image1>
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
		<FORM action="kensaku_Top.asp" method="post" id=form2 name=form2>
			<INPUT type="image" src="../Image/button/back.gif" name="OK" border="0" WIDTH="85" HEIGHT="27">
			<input type="hidden" name="hidKeyword" value="<%=Request("hidKeyword")%>">
			<input type="hidden" name="hidSSentaku" value="<%=Request("hidSSentaku")%>">
			<input type="hidden" name="hidSQL1" value="<%=Request("hidSQL1")%>">
			<input type="hidden" name="hidKensakuJoken" value="<%=Request("hidKensakuJoken")%>">
			<input type="hidden" name="hidKensakuHoho" value="<%=Request("hidKensakuHoho")%>">
			<input type="hidden" name="hidUserflg" value="<%=Request("hidUserflg")%>">
			<input type="hidden" name="hidKaito"  value="<%=Request("hidKaito")%>">
			<input type="hidden" name="hidKeisai" value="<%=Request("hidKeisai")%>">
			<input type="hidden" name="hidSTitle" value="<%=Request("hidSTitle")%>">
			<input type="hidden" name="hidSNaiyo" value="<%=Request("hidSNaiyo")%>">
			<input type="hidden" name="hidSTokosya" value="<%=Request("hidSTokosya")%>">
			<input type="hidden" name="hidGyom" value="<%=Request("hidGyom")%>">
			<input type="hidden" name="hidYokuaru" value="<%=Request("hidYokuaru")%>">
			<input type="hidden" name="hidKensakuflg" value="<%=Request("hidKensakuflg")%>">
		</FORM>
	</TD>
</TR>
</TABLE>
</BODY>
</HTML>

<%
End Sub
%>


