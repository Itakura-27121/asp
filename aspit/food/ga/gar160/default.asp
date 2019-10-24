<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : default.asp
'*  版数            : 001
'*  機能概要        : フレーム分割
'*  備考            :
'*  更新履歴        : 2001/09/27 Ver 001 版数を001とする  by 中本
'*                  : 2001/12/01 Ver 1.0.2 部門別出力の際のＳＱＬ修正（部門別ＫＥＹにRtrimを付加） By Yamaguchi
'*                  : 2002/04/24 Rev 1.1.2 ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*                  : 2002/05/01 Rev 1.1.2 年度の取得関数変更  by 宮城
'*                  : 2002/06/11 Rev 1.2.2 地区別／業態別表示対応  by 中本
'*                  : 2002/06/17 Rev 1.3.2 店舗開店日・閉店日追加対応  by 中本
'*                  : 2002/06/26 Rev 1.3.2 帳票選択追加  by 宮城
'*                  : 2002/07/09 Rev 1.4.2 帳票選択、出力方法変更  by 中本
'*                  : 2003/02/26 Rev 1.4.3 年度チェックをコメント化  by 不老
'*                  : 2003/06/16 Rev 3.6.16 初期表示日付を変更  by 山村
'*                  : 2004/07/07 Rev 4.7.7 gar490とcrw.aspを共有,業態別売上基本対応  by 山村 
'*                  : 2006/03/24 Rev 6.3.24 店舗名セレクトボックス幅拡張  by toho大森
'*                  : 2006/05/25 Ver 6.5.26 メニューグループ単位のABC分析
'*                                          ActiveReport2.0対応 by T.Yoshimura
'*            　　　: 2009/03/09 Ver 9.3.9 地区計のときのバグ修正 by 大庭
'*            　　　: 2009/05/07 Ver 9.5.7 税抜原価率計算対応 by 片平
'*          　　　　: 2009/06/08 Rev 9.6.8  PF2次フェーズ対応 by 北原
'*          　　　　: 2010/03/05 Rev 10.3.3 帳票SVF化対応、FCｼﾞｰ機能・SVR機能対応、gar490/crw.aspより移行 by 後藤
'*            　    : 2012/05/09 Rev 12.5.9 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*                  : Rev 18.10.31 ランクの計算式誤りのため、新画面と合わせるよう修正 by 末永
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<!-- Revision 18.10.31 -->
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
//-->
</script>
<title>ABC分析</title>
</head>

<%
	SESSION("PROCID") = "GAR160"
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
<!--	<frameset rows="180px,*" frameborder="YES" border="1" framespacing="1" cols="*">-->
<!--		<frameset cols="*,610px,110px" frameborder="YES" border="1" framespacing="1" cols="*">-->
	<frameset rows="200px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,700px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
<% '2006/05/22 Ver 6.5.26 by T.Yoshimura----END %>
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(上中)-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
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
