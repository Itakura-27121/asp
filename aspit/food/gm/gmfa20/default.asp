<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.1.4 -->

<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : フレームを表示
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 ?A???d001?A??E?e  by ?a?Js
'*              : 2001/04/17 Ver 002 METAA?CT?I?E?u?I?X?@by ?N?c
'*              : 2001/11/16 Ver 002 ?d?u?a?N?R???!?E?o?^?????o?d???C?A  by ?{?e
'*              : 2001/12/11 Ver 002 ?X?U?N?R???!?E?o?^?s?A???G???[?C?3  by ?{?e
'*              : 2001/12/18 Ver 003 ?G???[???b?Z?[?W?I?C?A  by ?{?e
'*              : 2001/12/26 Ver 004 ?A?O???N?R???I?A?O?-???a?T?I?`?F?b?N?3?o  by ?{?e
'*              : 2002/03/11 Ver 005 ?X?g?A?h?E?N?R?3??a?f?t???O?d?o??a?n??E  by ?{?e
'*              : 2002/07/19 Ver 006 ?!?E?o?^???I?-???a?T?R???{?I?s?i???C?3  by ?{?e
'*              : 2003/03/03 Ver 007 M_?-???a?T?EM_?A?O?-???a?T?dM_?e?A?EM_?X?U?A?R?t??P  by ?s?V
'*              : 2003/09/16 Ver 007 SELECT?EORDER BY?d?t?A  by ?R?o
'*              : 2003/11/19 ?G???[???b?Z?[?W?C?3  by ?R?o
'*              : 2003/12/15 ?H?T?R?[?h?E?H?T?????o?@?\?C?A  by toho?a?X
'*              : 2003/12/24 Ver 005 ?I???u?\?|?I??  by toho?a?X
'*              : 2006/10/30 Ver 6.10.30 取扱終了日の表示追加 by T.Yoshimura
'*              : 2009/11/25 Rev 9.11.25 閉店非表示対応  by 池松
'*              : Rev 11.12.19 食材コード表示追加、終了食材背景グレー表示処理追加 by 田坂
'*              : Rev 13.5.15  未承認食材のオーダーブック登録対応、オーダーブック自動生成対応 by 佐藤
'*              : Rev 13.5.15  オーダーブック登録状況確認機能追加対応、オーダーブック全選択・全選択解除追加対応 by 佐藤
'*              : Rev 13.6.29  使用食材選択マスタの設定が反映されていない不具合を修正 by 田坂
'*              : Rev 13.7.5   店舗仕入先選択マスタの設定が反映されていない不具合を修正 by 田坂
'*              : Rev 13.8.2   半製品選択時、検索結果無しになる不具合を修正 by 田坂
'*              : Rev 13.8.29  上記対応で企業食材マスタありきになってしまった不具合を修正 by 土井
'*              : Rev 14.7.29  発注分類名指定検索時にエラーとなるバグ修正 by 鈴木
'*              : Rev 21.11.02 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3 by 吉村
'*              : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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

<script type="text/javascript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>

<title>オーダブックマスタ(食材指定)</title>
</head>

<%

	SESSION("PROCID") = "GMF260"	'Insert 2001/03/16(Fri) By Yamaguchi.
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	
	' 画面の使用制限チェック
	call csCheckUseFunction(SESSION("PROCID"))

	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="245px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,480px,120px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" 
				src="kensaku.asp?hidFromGMF210=<%=Request("hidFromGMF210")%>&hidKSyokuzaiCd=<%=Request("hidKSyokuzaiCd")%>&hidKSyokuzaiNm=<%=Request("hidKSyokuzaiNm")%>&hidKigyoCd=<%=Request("hidKigyoCd")%>" 
				marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp?hidFromGMF210=<%=Request("hidFromGMF210")%>" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="auto" src="../null.asp" marginheight="5px" marginwidth="5px">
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
