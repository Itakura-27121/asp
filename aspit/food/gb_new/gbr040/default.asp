<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 21.12.10 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2001/08/08 Ver 001 版数を001とする  by 大谷
'*              : 2001/11/08 Ver 002 締日PA対応		  by 宮城
'*              : 2001/12/25 Rev 1.2.2   バグ修正(デフォルト日付が正しく表示されない) by 山村
'*              : 2002/02/06 Rev 1.3.2   単価追加対応		  by 宮城
'*              : 2002/04/01 Rev 1.3.3   ソート順の修正	  by 山村
'*              : 2002/04/03 Rev 1.3.3   ソート順追加		  by 宮城
'*              : 2002/04/24 Rev 1.4.3   ①DLL名の定数化②帳票作成処理開始ﾒｯｾｰｼﾞ表示  by 中本
'*              : 2002/04/26 Rev 1.5.3   年月の初期表示変更  by 中本
'*              : 2003/04/17 Rev 1.5.4   勤怠実績をメインに表示する  by 山村
'*              : 2003/10/10 Rev 3.10.10 レスポンス改善  by 山村
'*              : 2004/01/13 Rev 4.1.13  1/1からの累計がない場合に表示されないバグ修正  by 山村
'*              : 2005/04/08 Rev 5.4.8   レイアウト大幅変更・rpxを使用 by nishimura
'*              : 2005/06/01 Rev 5.6.1   FC判断部を型をそろえて比較するように修正 by nishimura
'*              : 2006/05/25 Rev 6.5.30  検索条件を追加(部署名,管理区分,表示所属)
'*              :                        ソート順選択をラジオボタンからセレクトボックスに変更 by 安倍
'*              : 2006/10/10 Rev 6.10.10 部署が変わった場合に正しく表示されないバグ修正 by 山村
'*              : 2007/03/12 Rev 7.3.12  部署が変わった場合に正しく表示されないバグ修正(追加修正) by 山村
'*              : 2007/08/06 Rev 7.8.6   ｢日付範囲指定｣の機能追加 by 大庭
'*              : 2008/06/17 Rev 8.6.18  日付範囲指定時の範囲判定不具合を修正 by 安倍
'*              : 2009/01/13 Rev 9.1.13  応援入力支援機能追加 by 北原
'*              : 2009/04/06 Rev 9.4.6   応援の計算が小数点を加味されていなかったため修正 by 山村
'*              : 2009/05/08 Rev 9.5.8   丸一日応援(他店からの応援)に行ったデータがある場合エラーとなる不具合修正 by M.Iiduka
'*              : 2009/06/11 Ver 9.6.11  複数店舗選択機能追加、閉店店舗非表示対応 By 大庭
'*              : 2009/07/07 Rev 9.7.7   応援有時の労働時間及び人件費のﾊﾞｸﾞ修正  by 北原
'*              : 2009/11/11 Rev 9.11.11 月度指定で締済の場合、集計ファイルより単価を取得 by M.Iiduka
'*              : 2009/12/07 Rev 9.12.7  基本単価が0の場合、表示単価にUp額を適用しないように修正 by 鈴木
'*              : 2010/01/05 Rev 10.1.5  年跨ぎのSP設定がある場合の日付範囲バグ修正 by M.Iiduka
'*              : 2010/2/24 Ver 10.2.24 帳票SVF対応、SVR対応 By 大庭
'*              : 2010/06/07 Ver 10.6.7 実績がない(実労働=0)の場合に表示されないバグ修正 By 山村
'*              : 2010/07/07 Ver 10.7.7 応援時間表示不正のバグ修正 By 樋野
'*              : 2011/03/07 Ver 11.3.7 配送部門が表示されないバグ修正 By 山村
'*              : 2012/04/16 Ver 12.4.16 日付範囲指定時に人件費累計が正しく表示されないバグ修正 By 山村
'*              : Rev 12.5.29 FCｼﾞｰで店舗指定したときに、単価設定が正しく取得できていなかったバグ対応 by 土井
'*              : Rev 12.9.3 対象期間の指定によってSP設定が表示されないバグ修正 by 鈴木
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
-->
</script>
<title>勤怠集計表</title>
</head>

<%
	SESSION("PROCID") = "GBR040"	'Insert 2001/03/16(Fri) By Yamaguchi.
	'メイン
	call asMain
	
Sub asMain()

	'セッションの値設定
	call cfSessionSet
	' 画面の使用制限チェック
	Call csCheckUseFunction(SESSION("PROCID"))
	'セッションチェック
	if not cfSessionChk then exit sub
	%>
	<frameset rows="265px,*" frameborder="YES" border="1" framespacing="1" cols="*">
		<frameset cols="*,568px,110px" frameborder="YES" border="1" framespacing="1" cols="*">
			<!--タイトル部分のファイル指定(上左)-->
			<frame name="fraTitle" scrolling="no" src="title.asp" marginheight="5px" marginwidth="5px">
			<!--検索部分のファイル指定(上中)-->
			<frame name="fraKensaku" scrolling="no" src="kensaku.asp" marginheight="5px" marginwidth="5px">
			<!--コマンド部分のファイル指定(上右)-->
			<frame name="fraCommand" scrolling="no" src="command.asp" marginheight="5px" marginwidth="5px">
		</frameset>
		<!--ﾌﾟﾚﾋﾞｭｰ部分のファイル指定(下)-->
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
