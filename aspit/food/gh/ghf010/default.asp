<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.10.29-->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 画面を表示
'*  備考        :
'*  更新履歴    : 2001/02/16 Ver 001 版数を001とする  by 志藤
'*              : 2002/07/03 Rev 1.3.2 締時間をまたぐ入力チェック  by 宮城
'*              : 2002/09/05 Rev 1.3.3 発注日の年範囲変更(過去２年選択から未来１年選択に)  by 宮城
'*              : 2002/09/24 Rev 1.4.3 週間発注対応  by 山村
'*              : 2003/03/11 Rev 1.4.4 発注日のバグ修正（12/31の00:00～04:00)  by 山村
'*              : 2003/06/25 Rev 3.6.25 ﾒﾆｭｰ分表示区分の追加  by 藤田
'*              : 2003/09/05 Rev 3.9.4 部門がある場合は必須にするように変更  by 山村
'*              : 2003/12/12 Rev 3.12.15 部門別発注分類対応  by 山村
'*              : 2004/08/06 Rev 4.8.6 基点日設定追加対応  by toho大森
'*              : 2005/05/16 Rev 5.5.16 科目指定対応  by 山村
'*              : 2005/05/18 Rev 5.5.18 週間発注入力(メニュー計算)起動対応  by toho大森
'*              : 2005/06/13 Rev 5.6.13 基点日設定追加対応(翌日)  by toho大森
'*              : 2006/02/15 Rev 6.2.16 メニュー遷移制御機能を追加 by 安倍
'*              : 2007/05/10 Rev 7.5.10 発注ﾒﾆｭｰ表示変更対応 by 飯塚
'*              : 2009/03/03 Rev 9.3.3 発注分類表示順区分判定追加 閉店店舗対応 by 大庭
'*              : 2010/09/01 Rev 10.9.1 店舗検索機能追加、終了部門非表示対応、ユーザ単位での保存機能対応 by 山村
'*              : 2011/03/16 Rev 11.3.16 iPad/iPhone対応 by 神田
'*              : 2011/09/20 Rev 11.9.20 全部門登録対応 by y.ikematsu
'*              : Rev 11.11.8 ﾏﾙﾁ端末対応 by 神田
'*              : Rev 12.6.11 部門をセーブしている際に発注分類が選択なししかでないバグ修正 by yamamura
'*              : Rev 15.10.8  No.15_058 iOS9対応 画面レイアウト崩れ対応 by 吉村
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'************************************************************************
%>
<%
	SESSION("PROCID") = "GHF010"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet

	'セッションチェック
	if not cfSessionChk then exit sub

'' add-sta 2006/02/15 by Abe
	' 現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
	Call csCheckUseFunction(SESSION("PROCID"))
'' add-end 2006/02/15 by Abe

	'使用ﾃﾞﾊﾞｲｽﾁｪｯｸ
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		Response.Redirect("meisai_ipad.asp?pPop=" & Request("pPop"))
		Exit Sub
	End If
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ
		Response.Redirect("meisai_iphone.asp?pPop=" & Request("pPop"))
		Exit Sub
	End If

	'PCﾛｸﾞｵﾝ時
	Call asMakePcDefault()


End Sub
%>

<%
Sub asMakePcDefault()
'************************************************************************
'*  関数名　　: Sub asMakePcDefault() 
'*  版数　　　: 001
'*  機能概要　: PCﾛｸﾞｵﾝ時のﾌﾚｰﾑ分け
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2011/03/16 Rev 11.3.16 新規作成 by 神田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>発注条件設定</title>
<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化
-->
</script>
</head>
	<frameset rows="105px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,100px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="15px" marginwidth="5px">
		</frameset>
		<!--明細部分のファイル指定-->
		<frame name="fraMeisai" scrolling="no" src="meisai.asp?pPop=<%= Request("pPop") %>" marginheight="5px" marginwidth="5px">
	</frameset>
	
	<!--フレームが使用できないブラウザでの処理-->
	<noframes>
	<body>
	<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
	</body>
	</noframes>
</html>
<%
End Sub
%>

