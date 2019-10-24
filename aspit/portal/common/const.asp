<!-- Revision 9.9.2 const -->
<%
'**************************************************************
'共通グローバル変数宣言
'**************************************************************

'スタイルシート
	Const PORTAL_STYLESHEET = "../portal/common/ss_portal.css"	'ﾎﾟｰﾀﾙ用
	Const PORTAL_SUBWIN_STYLESHEET = "../../portal/common/ss_portal_subwin.css"

'ポップアップ表示ファイル
	Public agarrPouUpFileExtentionsImage(2) '画像形式
	agarrPouUpFileExtentionsImage(0) = "JPG"
	agarrPouUpFileExtentionsImage(1) = "GIF"
	agarrPouUpFileExtentionsImage(2) = "BMP"
	Public agarrPouUpFileExtentionsPdf(0) 'PDF形式
	agarrPouUpFileExtentionsPdf(0) = "PDF"
	
'メール送信関連
	CONST GCON_MAILSERVER="192.168.99.246"
	CONST GCON_ADDRESS_FROM="ASPIT<test.from@cosmicb.co.jp>"
	CONST GCON_ADDRESS_REPLYTO="ASPIT<setsuko.ohba@cosmicb.co.jp>"
	CONST GCON_ADDRESS_ASPITADMIN="info@f-aspit.com"

%>