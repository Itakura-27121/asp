<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : FDBメニュー別商品情報
'*  備考        :
'*  更新履歴    : 2008/12/02 Ver 8.12.2 新規作成  by M.Iiduka
'*              : 2009/04/14 Ver 9.4.14 商品情報検索追加、半製品情報表示対応  by 鈴木
'*              : 2009/05/20 Ver 9.5.20 原材料・原材料原産地のあいまい検索への複数入力対応  by 鈴木
'*              : 2009/11/13 Ver 9.11.13 アレルゲンコンタミ、非公開項目対応 by 池松
'*              : 2012/06/14 Rev 12.6.14 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 14.7.18   No.14_004 食の安心情報 カレンダー追加対応・レシピ展開処理追加 by 吉村
'*              : Rev 15.5.28   起動ﾊﾞｯﾁ処理変更(ﾚｼﾋﾟ展開SQL変更)対応 by 田中
'*				: Rev 15.8.3	業態検索追加 by 末永
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902)ｱﾚﾙｹﾞﾝ情報に*:後日登録を追加 by 酒匂
'*				: Rev 21.3.31 【保守対応】No.237 食の安心メニュー別商品情報新メニュー部門対応(help-6571) 西野
'*  特記事項    : ★★★★★★★★★★★★★★★★★★★★★
'*              : ★ 次回改修時にexe呼び出し個所を改修し、★
'*              : ★ このコメントを削除する事             ★
'*              : ★★★★★★★★★★★★★★★★★★★★★
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->


<!-- Rev 21.3.31 -->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>メニュー別商品情報</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "FMR060"
	'メイン
	Call asMain
	
Sub asMain()
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
		
	%>
<frameset rows="80px,*,60px" frameborder="YES" border="1" FRAMESPACING="1" cols="*"> 
	<frameset cols="*,250px" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp"  marginheight="5px" marginwidth="5px">
	</frameset>

	<!--明細のファイル指定(真ん中)-->
	<frame name="fraMeisai" scrolling="auto" src="meisai.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
	<!--NULLのファイル指定(下)-->
	<frame name="fraResult" scrolling="no" src="../null.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
</frameset>

<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
	<%
end sub
%>
