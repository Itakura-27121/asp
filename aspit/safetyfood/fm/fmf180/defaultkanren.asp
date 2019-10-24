<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : defaultkanren.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2010/10/14 Rev 10.10.14 新規作成　by 神田
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->

<html>
<!--Revision 10.10.14 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>商品関連付</title>

</head>

<script language="javascript">
<!--
	history.forward(); 
-->
</script>

<%
	SESSION("PROCID") = "fmf180"
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	%>
	<frameset cols="350px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,235px,60px" frameborder="YES" border="1" framespacing="1" cols="350px">
			<!--一覧部分のファイル指定(左上)-->
			<frame name="fraList_k" scrolling="auto" src="../fmf030/list.asp?hidGyosyaCd=<%=request("hidGyosyaCd")%>&hidGyosyaNm=<%=request("hidGyosyaNm")%>&hidShokuzaiCd=<%=request("hidShokuzaiCd")%>&hidShokuzaiNm=<%=request("hidShokuzaiNm")%>&hidSelectKigyoCd=<%=request("hidSelectKigyoCd")%>&hidTransFlg=<%=request("hidTransFlg")%>
															&hidKigyoShokuCd=<%=Request("hidKigyoShokuCd")%>&hidKigyoShokuNm=<%=Request("hidKigyoShokuNm")%>" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(左中)-->
			<frame name="fraKensaku_k" scrolling="no" src="../fmf030/kensakukanren.asp?hidGyosyaCd=<%=request("hidGyosyaCd")%>&hidGyosyaNm=<%=request("hidGyosyaNm")%>&hidShokuzaiCd=<%=request("hidShokuzaiCd")%>&hidShokuzaiNm=<%=request("hidShokuzaiNm")%>&hidSelectKigyoCd=<%=request("hidSelectKigyoCd")%>&hidTransFlg=<%=request("hidTransFlg")%>
															&hidKigyoShokuCd=<%=Request("hidKigyoShokuCd")%>&hidKigyoShokuNm=<%=Request("hidKigyoShokuNm")%>" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand_k" scrolling="no" src="../fmf030/commandkanren.asp?hidTransFlg=<%=request("hidTransFlg")%>" marginheight="5px" marginwidth="5px">
		</frameset>
		<frameset frameborder="YES" border="1" framespacing="1" cols="*">
			<!--明細部分のファイル指定(右)-->
			<frame name="fraMeisai_k" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
		</frameset>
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
