<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 8.11.13 -->
<%
'************************************************************************
'*  ファイル名　  : n_default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<title>小口現金伝票入力</title>

</head>

<script language="javascript">
<!--
	history.forward(); 
-->
</script>


<%
	SESSION("PROCID") = "GFF130"
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	%>
	<frameset rows="120px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,590px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle_n" scrolling="no" src="n_title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraHeader_n" scrolling="no" marginheight="15px" marginwidth="5px"
			 src="n_header.asp?hidShinki=<%=request("hidShinki")%>&hidTenpoCd=<%=request("hidTenpoCd")%>
							  &hidTenpoNm=<%=request("hidTenpoNm")%>&hidTenpoKbn=<%=request("hidTenpoKbn")%>
                              &hidDenpyoNo=<%=request("hidDenpyoNo")%>&hidDate=<%=request("hidDate")%>
                              &hidKounyusaki=<%=request("hidKounyusaki")%>&hidKingaku=<%=request("hidKingaku")%>
				              &hidZandaka=<%=request("hidZandaka")%>&hidShimeFlg=<%=request("hidShimeFlg")%>
				              &hidKakuteiFlg=<%=request("hidKakuteiFlg")%>">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand_n" scrolling="no" src="n_command.asp?hidShimeFlg=<%=request("hidShimeFlg")%>&hidKakuteiFlg=<%=request("hidKakuteiFlg")%>" marginheight="5px" marginwidth="0px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai_n" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
