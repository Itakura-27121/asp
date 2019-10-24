<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->


<%
'************************************************************************
'*  ファイル名　: default.asp
'*  版数　　　　: 002
'*  機能概要　　: 初期画面表示
'*  備考　　　　:
'*  更新履歴　　: 2004/01/08 Ver 001 版数を001とする  by 山村
'*  更新履歴　　: Rev 13.2.25 曜日区分の追加
'*  　　　　　　: URLの引数によりログイン無しで使用できるよう処理追加 by 神田
'*              : Rev 17.4.24 No.17_023 発注締状況一覧のスマホ画面対応（s-694) by チュン
'************************************************************************

%>
<html>
<!-- Revision 17.4.24 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>発注締状況一覧</title>
</head>

<script language="javascript">
<!--
	history.forward(); 
-->
</script>

<%
    
	SESSION("PROCID") = "GJF120"	
	'メイン
	Call asMain
Sub asMain()    
	'URLにRequest値が存在する場合、自動でセッションをセットする
	If CStr(Trim(Request("hidAutoSession"))) = "1" Then
		SESSION("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL
		Session("ComType")    = CON_ASPIT
		Session("WK_ComType") = CON_ASPIT
		Session("ComCD")   = 99999999
		Session("BrcCD")   = 0        
		Session("LogonID") = "自動ログインユーザ"       
        ''		Session("WK_ComType") = CON_ASPIT
        ''		Session("LogonID")    = ""
	End If
      
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
If CStr(Session("WK_ComType"))<>CON_SIIRE Then
       
	%>
	<frameset rows="130px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,420px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--タイトル部分のファイル指定(上中)-->
            <%If(CStr(Trim(Request("hidAutoSession"))) = "1")Then%>
			    <frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidAutoSession=1" marginheight="5px" marginwidth="5px">
            <%Else%>
                <frame name="fraKensaku" scrolling="no" src="kensaku.asp?hidAutoSession="" " marginheight="5px" marginwidth="5px">
            <%End if%>
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">                          
		</frameset>
		<!--一覧部分のファイル指定(中)-->
		<frame name="fraList" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	
	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</html>
	<%
	Else
	%>
	<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frame name="fraList" scrolling="auto" src="list.asp" marginheight="5px" marginwidth="15px">
	</frameset>
	<%
	End If
	%>
	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
	</html>
<%	
end sub
%>
