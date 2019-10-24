<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : フレーム分割
'*  備考            :
'*  更新履歴        : 2004/06/14 Ver 001 版数を001とする  by 山村
'*  更新履歴        : 2004/06/21 Ver 4.6.21 画面表示変更　（FCｻﾞｰ⇒R、FCｼﾞｰ⇒E)  by toho大森
'*  更新履歴        : 2004/06/21 Ver 4.7.7 業態別ランク対応,gar160とcrw.asp共有 by 山村 
'*  更新履歴        : 2004/10/05 Ver 4.10.5 総合計表示、地区別表示のバグ対応 by 山村 
'*  更新履歴        : 2005/01/10 Ver 5.1.10 売上基本マスタの個別設定時にABCランクが異常となる不具合対応  by toho大森
'*  更新履歴        : 2005/02/02 Ver 5.2.2 入力とPOS集信でﾃﾞｰﾀ(名称)が若干異なるための対策  by 山村
'*                  : 2006/05/25 Ver 6.5.26 メニューグループ単位のABC分析
'*                                          ActiveReport2.0対応 by T.Yoshimura
'*  更新履歴        : 2008/02/08 Ver 8.2.12 H&H(数量が小数点)対応  by 山村
'*            　　　: 2009/03/09 Ver 9.3.9 地区計のときのバグ修正 by 大庭
'*            　　　: 2009/05/07 Ver 9.5.7 税抜原価率計算対応 by 片平
'*          　　　　: 2009/06/08 Ver 9.6.8 PF2次フェーズ対応 by 北原
'************************************************************************
%>

<html>
<!-- Revision 9.6.8 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ABC分析(F)</title>
</head>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>

<%
	SESSION("PROCID") = "GAR490"
'2006/05/25 Ver 6.5.26 by T.Yoshimura----BEGIN
	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
'2006/05/25 Ver 6.5.26 by T.Yoshimura----END
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----BEGIN %>
<!--	<frameset rows="165px,*" frameborder="YES" border="1" framespacing="1" cols="*">-->
<!--		<frameset cols="*,640px,110px" frameborder="YES" border="1" framespacing="1" cols="*">-->
	<frameset rows="200px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,710px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----END %>
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraList" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
		<frame name="fraPreview" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
