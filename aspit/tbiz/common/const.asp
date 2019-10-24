<!-- Revision 8.12.4 const -->
<%
'**************************************************************
'共通グローバル変数宣言
'**************************************************************
CONST GCON_KENSA = 1
CONST GCON_KANSA = 2
CONST GCON_KAIZENTEIAN  = 3
CONST GCON_KYOIKUSHIDOU = 4
CONST GCON_SONOTA  = 5

CONST GCON_MAIN = "1"
CONST GCON_CUSTOMER = "2"
CONST GCON_DELIVERY = "3"

CONST GCON_KENSAFLG_KENSA = "1"
CONST GCON_KENSAFLG_SONOTA = "2"

CONST GCON_ID_ADMIN = "9999"
CONST GCON_DAMMYCHUBUNRUI = 999


'**************************************************************
'共通グローバル変数宣言（Config）
'**************************************************************

'メール関連

CONST GCON_SERVER="192.168.99.246"
'CONST GCON_DOMAIN="to-ho.co.jp"
CONST GCON_FROMMAIL="トーホービジネスサービス<test.from@cosmicb.co.jp>"
CONST GCON_REPLYTO="トーホービジネスサービス<setsuko.ohba@cosmicb.co.jp>"
CONST GCON_PWCHANGE_URL = "http://aspitweb/aspit/tbiz/default_pw.asp"
CONST GCON_TOHOGROUP_URL = "http://www.to-ho.co.jp/index.html"

'ヘッダー
PUBLIC agMailHeader 
agMailHeader = "**********************************************************************" & vbCrlf & _
               "このメールは、株式会社トーホービジネスサービスの品質管理代行サービス" & vbCrlf & _
               "サイトより自動的に送信されています。" & vbCrlf & _
               "**********************************************************************" & vbCrlf

'フッダー
PUBLIC agMailFooter
agMailFooter = "**********************************************************************" & vbCrlf & _
               "このメールは、株式会社トーホービジネスサービスの品質管理代行サービス" & vbCrlf & _
               "サイトより自動的に送信されています。" & vbCrlf & _
               "このメールに心当たりのない場合やご不明な点がある場合は、お手数ですが" & vbCrlf & _
               GCON_REPLYTO & " までご連絡ください。" & vbCrlf & _
               "**********************************************************************" & vbCrlf

'電話問い合わせ先
CONST GCON_TELINQUIRY_COMPANY = "株式会社トーホービジネスサービス"
CONST GCON_TELINQUIRY_SECTION = "営業部"
CONST GCON_TELINQUIRY_NO = "078-845-2475"
%>