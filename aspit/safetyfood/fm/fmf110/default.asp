<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 22.6.8 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : FDB商品情報履歴
'*  備考        :
'*  更新履歴    : 2009/11/04 Rev 9.11.4   新規作成 By 池松 
'*              : 2010/07/06 Rev 10.7.6   非公開項目取得SQL文に利用者区分を追加
'*              :                         PB/NB分類ｺｰﾄﾞを追加　by 神田
'*              : 2010/08/04 Rev 10.8.4   PB/NB分類ｺｰﾄﾞを食材ﾏｽﾀから参照　by 神田
'*              : 2010/10/27 Rev 10.10.27 画像データ表示時のバグ修正 by 鈴木
'*              : Rev 12.11.8 前へボタンを押してもデータが変わらない不具合を修正
'*              :             画像情報の画像区分のリストが重複して表示される場合がある不具合を修正
'*              :             画像情報選択時にJavaScriptエラーが発生する事がある不具合を修正 by 田坂
'*              :             画像区分('G09','G10','G99')の場合、更新日時が正しく無い不具合を修正 by 田坂
'*              : 2014/05/20  Rev 14.4.30  食の安心１次対応 (DB項目追加他) by 鶴田
'*              :             既存バグ修正 by 鶴田
'*              :             企業ユーザでログインした場合、画像区分('G09','G10','G99')を選択するとデータベース異常が発生する不具合の修正
'*              :             画像区分('G09','G10','G99')でダウンロード処理をすると停止(デバッガが起動)する不具合の修正
'*              : Rev 16.5.27 16_019 FDB画像履歴データ削除対応 by 八太
'*              : Rev 22.1.11  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.6.8   V2A9-278 食の安心情報サービス　アレルゲン項目追加対応（s-1128）by 横尾
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>商品情報履歴</title>
</head>
<script type="text/javascript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>

<%
	SESSION("PROCID") = "FMF110"
	'メイン
	Call asMain
%>

<%
Sub asMain()
	
	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
%>
<frameset rows="60px,*" frameborder="YES" border="1" FRAMESPACING="1" rows="*"> 
	<frameset cols="*,250px" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--タイトル部分のファイル指定(上左)-->
		<frame name="fraTitle" scrolling="no" src="title.asp" MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--コマンド部分のファイル指定(上右)-->
		<frame name="fraCommand" scrolling="no" src="command.asp"  marginheight="5px" marginwidth="5px">
	</frameset>
	<frameset rows="80px,*" frameborder="YES" border="1" FRAMESPACING="1" cols="*">
		<!--検索のファイル指定(中)-->
		<frame name="fraKensaku" scrolling="no" 
		       src="kensaku.asp?hidOwnRegistFlg=<% = Request("OwnRegistFlg") %>&hidGyosyaCd=<%=Request("GyosyaCd")%>&hidMakerCd=<%=Request("MakerCd")%>&hidMakerPrvCd=<%=Request("MakerPrvCd")%>&hidComItemCd=<%=Request("ComItemCd")%>&hidSelYear=<% =Request("SelYear")%>&hidSelMonth=<% =Request("SelMonth")%>&hidSelDate=<%=Request("SelDate")%>&hidflgSecretHin=<%=Request("hidflgSecretHin")%>&hidflgSecretKak=<%=Request("hidflgSecretKak")%>" 
		       MARGINHEIGHT="5px" MARGINWIDTH="5px">
		<!--明細のファイル指定(下)-->
		<frame name="fraMeisai" scrolling="no" src="../null.asp" marginheight="5px" marginwidth="5px">
	</frameset>
</frameset>
<!--フレームが使用できないブラウザでの処理-->
<noframes>
	<body>
		<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。</p>
	</body>
</noframes>
</html>
<%
End Sub
%>
