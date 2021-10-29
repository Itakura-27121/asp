<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.10.29 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2002/02/14 Ver 001 版数を001とする  by 中本
'*              : Rev 12.5.23 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 12.9.9  新ﾚｼﾋﾟに対応 by 酒匂
'*              : Rev 13.7.9 レシピ展開方法変更(アイビー) by 福岡
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>メニュー廃棄入力</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<%
	SESSION("PROCID") = "GGF080"
		
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction("GGF070")
	
	%>
	<frameset cols="*" frameborder="YES" border="1" framespacing="1" rows="120px,*,70px">
		<frameset rows="*" frameborder="YES" border="1" framespacing="1" cols="*,620px,100px">
			<!--タイトル部分のファイル指定(上右)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<% if Request("hidProcID") <> "" then%>
				<frame name="fraList" scrolling="no" 
					   src="list.asp?hidProcID=<%=Request("hidProcID")%>
									&hidHaikibi=<%=Request("hidHaikibi")%>
									&hidTenpoCd=<%=Request("hidTenpoCd")%>
									&hidTenpoNm=<%=Request("hidTenpoNm")%>
									&hidBumonCd=<%=Request("hidBumonCd")%>
									&hidBumonNm=<%=Request("hidBumonNm")%>"
					   marginheight="5px" marginwidth="5px">
				<!--コマンドボタン部分のファイル指定(上左)-->
				<frame name="fraCommand" scrolling="no" src="command.asp?hidProcID=<%=Request("hidProcID")%>" marginheight="5px" marginwidth="5px">
			<% else%>			
				<frame name="fraList" scrolling="no" src="list.asp" marginheight="5px" marginwidth="5px">
				<!--コマンドボタン部分のファイル指定(上左)-->
				<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
			<% end if%>
		</frameset>
		<!--明細部分のファイル指定(中)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
		<!--入力部分のファイル指定(下)-->
		<frame name="fraUpdate" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
	</frameset>
	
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
