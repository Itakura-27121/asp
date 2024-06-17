<!-- Rev 24.6.17 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common_t/include.asp"-->
<!--#INCLUDE FILE="../common/multidevice.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 画面を表示
'*  備考        :
'*  更新履歴    : Rev 11.4.25  新規作成 by 鈴木
'*              : Rev 11.10.11 URLパスに"../food/"を追加 by 吉村
'*              : Rev 12.1.16  csSessionSetLogonDevice → csSessionSetLogonDevice_t by 吉村
'*              : Rev 12.9.25  メニューボタンのヒント表示対応
'*              :              重複メニューを非表示 by 鈴木
'*              : Rev 12.9.25  画面遷移（TOPﾎﾟｰﾀﾙ⇒勤怠入力）対応 by 高木
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'*              : Rev 18.7.23  No.18_014 ポータル機能強化 ポータルURLを定数に置換 by 鈴木
'*              : Rev 20.3.13  No.118 縦に長いスマホ画面で各ポータル画面で余白が出来てしまう(help-5385) by 川村
'*              : Rev 24.6.17  V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'************************************************************************
	
	'↓↓↓ 遷移元ページで設定する値 ↓↓↓
	Dim agstrDefault_HeaderTitle		'ページタイトル
	Dim agintDefault_SystemId			'システムID
	Dim agintDefault_SystemLoginKbn		'システムログイン者区分
	Dim agstrDefault_CssFilePass		'CSSファイルパス
	Dim agstrDefault_PortalPagePass		'ポータルページパス
	Dim agstrDefault_BackImageHeader	'ヘッダ部の背景画像
	Dim agstrDefault_BackImageCategory	'アテゴリ部の背景画像
	Dim agstrDefault_MenuTitleImage   	'メニュータイトル画像
	'↑↑↑ ------------------------ ↑↑↑
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain() 
'*  機能概要    : ポータル画面表示処理を実行
'*  引数        : 無し
'*  備考        : 各機能ポータルのdefault.aspから呼び出される
'*  更新履歴    : Rev 11.4.25  新規作成 by 鈴木
'*              : Rev 12.1.16  csSessionSetLogonDevice → csSessionSetLogonDevice_t by 吉村
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
    Dim xobjSpecificInfo
    Set xobjSpecificInfo = Nothing  '当面簡単ログオンリンク画面からの遷移を想定しない
    
    '--------------------------------------------------
    ' セッション処理
    '--------------------------------------------------
    'セッションチェック
    If Not cfValidateSessionAndRedirectLogon(xobjSpecificInfo) Then
        Exit Sub 'リダイレクトされたので終了
    End If
    
    If CStr(Session("ComType")) = CON_ASPIT Then
        '管理者のままでは利用不可（要ユーザログオン）
        'Call csOutputLogTxt(err.number, "asMain(default.asp):管理者のままでは利用不可（要ユーザログオン）", "Debug", "common")
        Response.Redirect (LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=3")
        Exit Sub
    End If
    
    '-----------------------------------------------
    ' セッションのワーク値セット
    '-----------------------------------------------
    Dim xBackup_WK_ComType
    Dim xBackup_WK_ComCD
    Dim xBackup_WK_ComName
    Dim xBackup_WK_BrcCD
    Dim xBackup_WK_BrcName
    xBackup_WK_ComType  = Trim(cfTryCStr(Session("WK_ComType")))
    xBackup_WK_ComCD    = Trim(cfTryCStr(Session("WK_ComCD")))
    xBackup_WK_ComName  = Trim(cfTryCStr(Session("WK_ComName")))
    xBackup_WK_BrcCD    = Trim(cfTryCStr(Session("WK_BrcCD")))
    xBackup_WK_BrcName  = Trim(cfTryCStr(Session("WK_BrcName")))
    Session("WK_ComType") = Session("ComType")
    Session("WK_ComCD")   = Session("ComCD")
    Session("WK_ComName") = Session("ComName")
    Session("WK_BrcCD")   = Session("BrcCD")
    Session("WK_BrcName") = cfNullToDefault(Session("BrcName"), "")
    'ログオン情報テーブルのセッション値を更新
    If xBackup_WK_ComType  <> Trim(cfTryCStr(Session("WK_ComType"))) Or _
        xBackup_WK_ComCD   <> Trim(cfTryCStr(Session("WK_ComCD"))) Or _
        xBackup_WK_ComName <> Trim(cfTryCStr(Session("WK_ComName"))) Or _
        xBackup_WK_BrcCD   <> Trim(cfTryCStr(Session("WK_BrcCD"))) Or _
        xBackup_WK_BrcName <> Trim(cfTryCStr(Session("WK_BrcName"))) Then
        If Not cfUpdateSessionValues(Nothing) Then
            Response.Redirect (LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=0")
            Exit Sub
        End If
    End If
    
	'-----------------------------------------------
	' ページ表示
	'-----------------------------------------------
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		Call asPortalHtml_ForSmartPhone
	Else
		Call asPortalHtml
	End If
	
End Sub
%>


<%
Sub asPortalHtml()
'************************************************************************
'*  関数名　　: Sub asPortalHtml() 
'*  機能概要　: ポータル画面のHTMLを生成する
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.4.25 新規作成 by 鈴木
'*			　: Rev 12.9.25 画面遷移（TOPﾎﾟｰﾀﾙ⇒勤怠入力）対応 by 高木
'************************************************************************
	Dim xQueryString
	Dim xhidden
	
	'クエリ文字列の設定
	xQueryString = ""
	xQueryString = xQueryString & "?hidSystemId=" & agintDefault_SystemId
	xQueryString = xQueryString & "&hidSystemLoginKbn=" & agintDefault_SystemLoginKbn
	xQueryString = xQueryString & "&hidCssFilePass=" & agstrDefault_CssFilePass
	xQueryString = xQueryString & "&hidBackImageHeader=" & agstrDefault_BackImageHeader
	xQueryString = xQueryString & "&hidBackImageCategory=" & agstrDefault_BackImageCategory
	xQueryString = xQueryString & "&hidMenuTitleImage=" & agstrDefault_MenuTitleImage
	xQueryString = xQueryString & "&hidSessionLogonId=" & Trim(CStr(Session("LogonId")))
	xQueryString = xQueryString & "&hidSessionKigyoCd=" & Trim(CStr(Session("Wk_ComCd")))
	xQueryString = xQueryString & "&hidSessionTenpoCd=" & Trim(CStr(Session("wk_BrcCd")))
	xQueryString = xQueryString & "&hidSessionComType=" & afGetUserKbn()
	xQueryString = xQueryString & "&hidSessionSSOFlag=" & cfIIf(Trim(CStr(Session("SSOLogonId"))) = "", 0, 1)
	
	xhidden = ""
	xhidden = xhidden & "?hidKigyoCd="	 & Trim(CStr(Request("hidKigyoCd")))	
	xhidden = xhidden & "&hidSelTenpo="  & Trim(CStr(Request("hidSelTenpo")))
	xhidden = xhidden & "&hidStartMode=1"
	xhidden = xhidden & "&hidBackUrl=" & PORTAL_TOP_URL & "?top"

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<title><%= agstrDefault_HeaderTitle%></title>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>
<frameset id="idFramesetHeader" rows="165px,*" cols="*" frameborder="1" border="1" framespacing="1">
	
	<%'(上)ヘッダ部のファイル指定%>
	<frame scrolling="no" name="fraHeader" src="../../../food/sys_portal/MenuHead.asp<%= xQueryString%>">
	
	<frameset id="idFramesetCategory" rows="*" cols="100px,*" frameborder="1" border="1" framespacing="1">
		<%'(下左)カテゴリ部のファイル指定%>
		<frame noresize scrolling="auto" id="idFrameCategory" name="fraCategory" src="../../../food/sys_portal/MenuCategory.asp<%= xQueryString%>">
		<%'(下右)メニュー部のファイル指定%>
		<frame noresize scrolling="auto" id="idFrameMenu" name="fraMenu" src="<%= agstrDefault_PortalPagePass & xhidden%>">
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
End Sub
%>

<%
Sub asPortalHtml_ForSmartPhone()
'************************************************************************
'*  関数名　　: Sub asPortalHtml_ForSmartPhone() 
'*  機能概要　: ポータル画面のHTMLを生成する(スマートフォン向け)
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.4.25 新規作成 by 鈴木
'************************************************************************
	Dim xQueryString
	
	'クエリ文字列の設定
	xQueryString = ""
	xQueryString = xQueryString & "?hidSystemId=" & agintDefault_SystemId
	xQueryString = xQueryString & "&hidSystemLoginKbn=" & agintDefault_SystemLoginKbn
	xQueryString = xQueryString & "&hidCssFilePass=" & agstrDefault_CssFilePass
	xQueryString = xQueryString & "&hidBackImageHeader=" & agstrDefault_BackImageHeader
	xQueryString = xQueryString & "&hidBackImageCategory=" & agstrDefault_BackImageCategory
	xQueryString = xQueryString & "&hidMenuTitleImage=" & agstrDefault_MenuTitleImage
	xQueryString = xQueryString & "&hidPortalPagePass=" & agstrDefault_PortalPagePass
	xQueryString = xQueryString & "&hidSessionLogonId=" & Trim(CStr(Session("LogonId")))
	xQueryString = xQueryString & "&hidSessionKigyoCd=" & Trim(CStr(Session("Wk_ComCd")))
	xQueryString = xQueryString & "&hidSessionTenpoCd=" & Trim(CStr(Session("wk_BrcCd")))
	xQueryString = xQueryString & "&hidSessionComType=" & afGetUserKbn()
	xQueryString = xQueryString & "&hidSessionSSOFlag=" & cfIIf(Trim(CStr(Session("SSOLogonId"))) = "", 0, 1)

	Response.Redirect("../../../food/sys_portal/noframe.asp" & xQueryString)
	
End Sub
%>