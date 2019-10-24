<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : defaultkanren.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/12/15 Rev 8.12.15 新規作成  by 北原
'*  　　　　　　　: 2009/04/21 Rev 9.4.21  ﾒｰｶｰ機能追加 by tamura
'*　　　　　　　　: 2010/10/14 Rev 10.10.14 企業食材CD,企業食材名称を追加(企業ﾛｸﾞｲﾝ食材関連付ﾏｽﾀ遷移時)　by 神田
'*　　　　　　　　: 　　　　　　　　　　　　使用可能ﾕｰｻﾞｰﾁｪｯｸを削除　by 神田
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
	SESSION("PROCID") = "fmf030"
	'メイン
	call Main
	
Sub Main()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub

'del Rev 10.10.14	
'	'使用可能ユーザであるかどうかチェック
'	call csCheckUseFunction(SESSION("PROCID"))
	
	%>
	<frameset cols="350px,*" frameborder="YES" border="1" framespacing="1" rows="*"> 
		<frameset rows="*,235px,60px" frameborder="YES" border="1" framespacing="1" cols="350px">
			<!--一覧部分のファイル指定(左上)-->
			<frame name="fraList_k" scrolling="auto" src="list.asp?hidGyosyaCd=<%=request("hidGyosyaCd")%>&hidGyosyaNm=<%=Server.URLEncode(request("hidGyosyaNm"))%>&hidShokuzaiCd=<%=Server.URLEncode(request("hidShokuzaiCd"))%>&hidShokuzaiNm=<%=Server.URLEncode(request("hidShokuzaiNm"))%>&hidSelectKigyoCd=<%=request("hidSelectKigyoCd")%>&hidTransFlg=<%=request("hidTransFlg")%>
															&hidKigyoShokuCd=<%=Server.URLEncode(Request("hidKigyoShokuCd"))%>&hidKigyoShokuNm=<%=Server.URLEncode(Request("hidKigyoShokuNm"))%>" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(左中)-->
			<frame name="fraKensaku_k" scrolling="no" src="kensakukanren.asp?hidGyosyaCd=<%=request("hidGyosyaCd")%>&hidGyosyaNm=<%=Server.URLEncode(request("hidGyosyaNm"))%>&hidShokuzaiCd=<%=Server.URLEncode(request("hidShokuzaiCd"))%>&hidShokuzaiNm=<%=Server.URLEncode(request("hidShokuzaiNm"))%>&hidSelectKigyoCd=<%=request("hidSelectKigyoCd")%>&hidTransFlg=<%=request("hidTransFlg")%>
															&hidKigyoShokuCd=<%=Server.URLEncode(Request("hidKigyoShokuCd"))%>&hidKigyoShokuNm=<%=Server.URLEncode(Request("hidKigyoShokuNm"))%>" marginheight="5px" marginwidth="5px">
			<!--コマンドボタン部分のファイル指定(左下)-->
			<frame name="fraCommand_k" scrolling="no" src="commandkanren.asp?hidTransFlg=<%=request("hidTransFlg")%>" marginheight="5px" marginwidth="5px">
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
