<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 18.7.23 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common_t/include.asp"-->
<!--#INCLUDE FILE="../common/multidevice.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2011/02/04 Ver 001 版数を001とする by 神田
'*              : Rev 11.9.8 Android対応 by 神田
'*              : Rev 11.10.17 ﾏﾙﾁ端末対応(ﾍｯﾀﾞｰ固定) by 神田
'*              : Rev 12.1.16 common/include.asp → common_t/include.asp および
'*              :      csSessionSetLogonDevice → csSessionSetLogonDevice_t by 吉村
'*              : Rev 12.9.25 ページタイトル変更 by 鈴木
'*              : Rev 12.11.13 メニュー定義取得方法変更 by 土井
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'*              : Rev 18.2.2   No.17_075 発注締状況表示機能の改修(s-796) by 吉村み
'*              : Rev 18.7.23  No.18_014 ポータル機能強化 新ポータルトップにリダイレクト by 鈴木
'************************************************************************
%>
<%
'Head用変数
Dim apstrComName	'ﾛｸﾞｲﾝﾕｰｻﾞ表示用
Dim apstrTitle1		'ﾀｲﾄﾙ文言
Dim apstrTitle2		'ﾀｲﾄﾙ文言
Dim apstrTopBtn_width
Dim apstrTopBtn_height
Dim apstrTopBtn_arrow

'Menu用変数
Dim apstrMenu()
Const P_CON_MENUID			= 0	'ﾒﾆｭｰID
Const P_CON_MENUNAME		= 1	'ﾒﾆｭｰ名
Const P_CON_SUBMENUID		= 2	'ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID
Const P_CON_SUBMENUNAME		= 3	'ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ名称
Const P_CON_ORDER			= 4	'表示順位
Const P_CON_TITLE			= 5	'ﾀｲﾄﾙ
Const P_CON_LINKURL			= 6	'LinkURL
Const P_CON_BOTTOMFLG		= 7	'TableBottomﾌﾗｸﾞ
Const P_CON_BREAKFLG		= 8	'Breakﾌﾗｸﾞ

Dim apintBtnCntRow	'横に並べるﾎﾞﾀﾝの個数

    '新ポータル(PHP)の場合、この画面は利用せずに新ポータルトップへのリダイレクトとする
    If InStr("/" & PORTAL_TOP_URL, LOAD_MAPPATH_2) > 0 Then
        Dim xRedirectUrl
        xRedirectUrl = "/" & PORTAL_TOP_URL & "/index"
        If Request("MenuId") <> "" Then
            xRedirectUrl = xRedirectUrl & "/MenuId:" & Request("MenuId")
        End If
        Response.Redirect (xRedirectUrl)
    End If

	Call asMain()


Sub asMain()
    
    '--------------------------------------------------
    ' セッション処理
    '--------------------------------------------------
    'セッションチェック
    If Not cfValidateSessionAndRedirectLogon(Nothing) Then
        Exit Sub 'リダイレクトされたので終了
    End If
    If (Session("WK_ComType")="") Then
        Response.Redirect (LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=0")
        Exit Sub
    End If
    
    '-----------------------------------------------
    ' セッションのワーク値セット
    '-----------------------------------------------
	'ﾒﾆｭｰIDをｾｯｼｮﾝｾｯﾄ
	If Request("MenuId") <> "" Then
		Session("MenuId") = Request("MenuId")
		Call csUpdateSessionMenuId()
	End If
    
    
	'Head部分処理
	Call asSetHeadName()

	'Menu部分処理
	If asGetMenuData() = False Then
		Exit Sub
	End If

	'Html表示
	Call asMakeHtml()


End Sub
%>

<%
Sub asSetHeadName()
'************************************************************************
'*　関数名　　: Sub asSetHeadName()
'*　版数　　　: 001
'*　機能概要　: ﾍｯﾀﾞｰ部分の名称設定
'*　引数　　　: 無し
'*　戻り値　　: 無し
'*　備考　　　:
'*　更新履歴　: 2011/02/04 Ver 001 版数を001とする by 神田 
'************************************************************************
Dim xUserName		'ﾛｸﾞｲﾝしているﾕｰｻﾞ名

	xUserName = SESSION("UserName")
	
	Select Case Cstr(Session("WK_ComType"))
	Case CON_ASPIT
	'ASPIT
		apstrComName = Session("ComName")
		If xUserName="" Or isnull(xUserName) Then
			apstrComName = Session("ComName")
		Else
			apstrComName = xUserName
		End If
	Case else
	'仕入先・企業・メーカー
		apstrComName = Session("WK_ComName") 
		'店舗・営業所選択判断
		If Cint(Session("WK_BrcCD"))<>0 Then
			apstrComName = apstrComName & "   " & Session("WK_BrcName")
		End If
		apstrComName = apstrComName
		If Cstr(Session("ComType"))=CON_ASPIT Then
		'管理者でﾛｸﾞｲﾝ中
			apstrTitle1 = "&nbsp;"
			apstrComName = apstrComName
			apstrTitle2 = "&nbsp;でログオン中"
		Else
		'ﾕｰｻﾞでﾛｸﾞｲﾝ中
			If xUserName="" Or isnull(xUserName) Then
				apstrTitle1 = "ようこそ"
				apstrComName = apstrComName
				apstrTitle2 = "&nbsp;さん"
			Else
				apstrTitle1 = "ようこそ"
				apstrComName = xUserName
				apstrTitle2 = "&nbsp;さん"
			End If
		End If
	End Select

	'ﾄｯﾌﾟﾎﾞﾀﾝのｻｲｽﾞ設定
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		apstrTopBtn_width  = "80"
		apstrTopBtn_height = "48"
		apstrTopBtn_arrow  = "16"
	Else
		apstrTopBtn_width  = "60"
		apstrTopBtn_height = "36"
		apstrTopBtn_arrow  = "9"
	End If

End Sub
%>

<%
Function asGetMenuData()
'************************************************************************
'*　関数名　　: Function asGetMenuData()
'*　版数　　　: 001
'*　機能概要　: ﾒﾆｭｰ部分のﾃﾞｰﾀ取得
'*　引数　　　: 無し
'*　戻り値　　: True:取得成功 / False:取得失敗
'*　備考　　　:
'*　更新履歴　: 2011/02/04 Ver 001 版数を001とする by 神田 
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xIdx		'ｶｳﾝﾀ
Dim xIdx2		'ｶｳﾝﾀ
Dim xCnt		'ｶｳﾝﾄ
Dim xMenuId		'控ﾒﾆｭｰID
Dim xSabuId		'控ｻﾌﾞﾒﾆｭｰID

	asGetMenuData = False		'戻値初期化

	'iPad使用時は、ﾒﾆｭｰﾎﾞﾀﾝ列数を "2" に
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		apintBtnCntRow = 2
	Else
		apintBtnCntRow = 1
	End If

	xSql = "SELECT M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
	xSql = xSql & ",M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID"
	xSql = xSql & ",ISNULL(M_ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ.ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ名称,'') AS ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ名称"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.表示順位"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.ﾀｲﾄﾙ"
	xSql = xSql & ",M_ﾒﾆｭｰ定義.LinkURL"
	xSql = xSql & ",0 AS Tableﾌﾗｸﾞ"
	xSql = xSql & ",0 AS Breakﾌﾗｸﾞ"
	xSql = xSql & ",ISNULL(M_ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ.ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID,0) AS 表示順ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID"
	'FROM
	xSql = xSql & " FROM M_ﾒﾆｭｰ定義"
	'JOIN
	xSql = xSql & " LEFT JOIN (SELECT * FROM M_未使用PGﾒﾆｭｰ" 
	xSql = xSql & "             WHERE 企業CD=" & Session("ComCd") 
	xSql = xSql & "               AND ﾕｰｻﾞID='" & Session("LogonID") & "') WK_未使用ﾒﾆｭｰ"
	xSql = xSql & "   ON M_ﾒﾆｭｰ定義.GPID=WK_未使用ﾒﾆｭｰ.GPID" 
	xSql = xSql & "  AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=WK_未使用ﾒﾆｭｰ.ﾒﾆｭｰID" 
	xSql = xSql & "  AND M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID=WK_未使用ﾒﾆｭｰ.ｻﾌﾞﾒﾆｭｰID" 
	xSql = xSql & "  AND M_ﾒﾆｭｰ定義.LinkURL=WK_未使用ﾒﾆｭｰ.LinkURL"
	'JOIN
	xSql = xSql & " LEFT JOIN M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ"
	xSql = xSql & "   ON M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号"
	'JOIN
	xSql = xSql & " LEFT JOIN M_ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ"
	xSql = xSql & "   ON M_ﾒﾆｭｰ定義.ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID = M_ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ.ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID"
	'WHERE
	xSql = xSql & " WHERE M_ﾒﾆｭｰ定義.GPID = " & Session("WK_ComType")
	xSql = xSql & "   AND WK_未使用ﾒﾆｭｰ.ﾒﾆｭｰID Is Null "
	xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID IN"
	xSql = xSql & "      (SELECT ﾒﾆｭｰ番号 FROM M_ﾕｰｻﾞ" 
	xSql = xSql & "        INNER JOIN M_ﾒﾆｭｰ管理" 
	xSql = xSql & "           ON M_ﾕｰｻﾞ.企業CD=M_ﾒﾆｭｰ管理.企業CD" 
	xSql = xSql & "          AND M_ﾕｰｻﾞ.ﾕｰｻﾞID=M_ﾒﾆｭｰ管理.ﾕｰｻﾞID"
	xSql = xSql & "        WHERE M_ﾕｰｻﾞ.企業CD=" & Session("WK_ComCd") 
	xSql = xSql & "          AND M_ﾕｰｻﾞ.店舗CD=" & Session("WK_BrcCd")
	xSql = xSql & "          AND M_ﾕｰｻﾞ.ﾕｰｻﾞID='" & Session("LogonID") & "')"
	xSql = xSql & "   AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.FDBﾒﾆｭｰﾌﾗｸﾞ,0) <> 1"
	xSql = xSql & "   AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.携帯ﾒﾆｭｰﾌﾗｸﾞ,0) <> 1"
	xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID <> 0"
	'※↓↓ﾏﾙﾁ端末対応が完了すれば、ﾀﾌﾞﾚｯﾄﾒﾆｭｰﾌﾗｸﾞ=2 ｽﾏｰﾄﾌｫﾝﾒﾆｭｰﾌﾗｸﾞ=2 を削除予定↓↓※
	'※↓↓iOSもAndroidも同じ処理になるため Rev 11.8.9↓↓※
	If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then
	    'Android Tabletの場合
		xSql = xSql & "   AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾀﾌﾞﾚｯﾄﾒﾆｭｰﾌﾗｸﾞ,0) = 2"
	End If
	If cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
		'Android SmartPhoneの場合
		xSql = xSql & "   AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｽﾏｰﾄﾌｫﾝﾒﾆｭｰﾌﾗｸﾞ,0) = 2"
	End If
	'※↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑※
	'▼ Rev 12.11.13 add
	' タブレットとスマホで使用可能メニューを区別
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ﾀﾌﾞﾚｯﾄ起動区分 <> 9"
	Else
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.ｽﾏｰﾄﾌｫﾝ起動区分 <> 9"
	End If
	'▲ Rev 12.11.13 end
	xSql = xSql & " ORDER BY CASE WHEN M_ﾒﾆｭｰ定義.ﾒﾆｭｰID = " & Session("MenuId") & "THEN 0 ELSE 1 END"
	xSql = xSql & "         ,M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順"
	xSql = xSql & "         ,M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
	xSql = xSql & "         ,表示順ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID"
	xSql = xSql & "         ,M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID"
	xSql = xSql & "         ,M_ﾒﾆｭｰ定義.表示順位"

	xResult = cfMkArraySearchData(xSql,xTemp,apstrMenu,true)
	
	Select Case xResult
	Case SQL_DATA_NONE
		Call asDisplayMsg(SQL_DATA_NONE)
		Exit Function
	Case SQL_NG
		Call csOutputLogTxt(err.number, "asGetMenuData(default.asp):" & err.Description & "【SQL】" & xSql, "Error","menu_tablet")
		Call asDisplayMsg(SQL_NG)
		Exit Function
	End Select
	
	'** ﾌﾗｸﾞの設定 *****
	xMenuId = 0
	xSabuId = 0
	xCnt = 1
	For xIdx = 0 To Ubound(apstrMenu,2)

		'*** Breakﾌﾗｸﾞの設定 ***
		If Cint(apstrMenu(P_CON_MENUID,xIdx)) <> xMenuId Or Cint(apstrMenu(P_CON_SUBMENUID,xIdx)) <> xSabuId Then
			If xIdx <> 0 Then
				apstrMenu(P_CON_BREAKFLG,xIdx-1) = 1
				xCnt = 1
			End If
		End If

		'*** Bottomﾌﾗｸﾞの設定 ***
		If Ubound(apstrMenu,2) < xIdx + (apintBtnCntRow - xCnt + 1) Then
			apstrMenu(P_CON_BOTTOMFLG,xIdx) = 1	'tableﾌﾗｸﾞ
			For xIdx2 = 1 To Ubound(apstrMenu,2)-xIdx
				'まだｻﾌﾞﾒﾆｭｰIDが存在している
				If ( Cint(apstrMenu(P_CON_MENUID,xIdx)) = Cint(apstrMenu(P_CON_MENUID,xIdx + xIdx2)) And _
				  Cint(apstrMenu(P_CON_SUBMENUID,xIdx)) <> Cint(apstrMenu(P_CON_SUBMENUID,xIdx + xIdx2)) ) Then
					apstrMenu(P_CON_BOTTOMFLG,xIdx) = 0	'tableﾌﾗｸﾞ
					Exit For
				End If
			Next
		Else
			For xIdx2 = 1 To apintBtnCntRow - xCnt + 1
				'まだｻﾌﾞﾒﾆｭｰIDが存在している
				If ( Cint(apstrMenu(P_CON_MENUID,xIdx)) = Cint(apstrMenu(P_CON_MENUID,xIdx + xIdx2)) And _
				  Cint(apstrMenu(P_CON_SUBMENUID,xIdx)) <> Cint(apstrMenu(P_CON_SUBMENUID,xIdx + xIdx2)) )  Then
					Exit For
				End If
				'ﾒﾆｭｰIDが違う
				If Cint(apstrMenu(P_CON_MENUID,xIdx)) <> Cint(apstrMenu(P_CON_MENUID,xIdx + xIdx2)) Then
					apstrMenu(P_CON_BOTTOMFLG,xIdx) = 1	'tableﾌﾗｸﾞ
					xCnt = 1
				End If
			Next
		End If
		If apintBtnCntRow = 1 And Cint(apstrMenu(P_CON_MENUID,xIdx)) <> xMenuId Then
			If xIdx <> 0 Then
				apstrMenu(P_CON_BOTTOMFLG,xIdx-1) = 1
			End If
		End If
		
		xCnt = xCnt + 1
		xMenuId = Cint(apstrMenu(P_CON_MENUID,xIdx))
		xSabuId = Cint(apstrMenu(P_CON_SUBMENUID,xIdx))
		If xCnt > apintBtnCntRow Then
			xCnt = 1
		End If
	Next

	asGetMenuData = True		'戻値設定

End Function
%>

<%
Sub asMakeHtml()
'************************************************************************
'*　関数名　　: Sub asMakeHtml()
'*　版数　　　: 001
'*　機能概要　: html表示
'*　引数　　　: 無し
'*　戻り値　　: 無し
'*　備考　　　:
'*　更新履歴　: 2011/02/04 Ver 001 版数を001とする by 神田 
'*            : Rev 18.2.2 No.17_075 発注締状況表示機能の改修(s-796) by 吉村み
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<title>ＡＳＰＩＴ管理用メニュー</title>
<%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then%>
<link rel="StyleSheet" type="text/css" href="ss_ipad.css">
<%Else%>
<link rel="StyleSheet" type="text/css" href="ss_iphone.css">
<%End If%>
<script src="../common/javascript/jquery.js"></script>
<script src="../common/javascript/tablet.js"></script>

<%If cfEqDeviceType(G_CON_DEVICE_IPAD) Then
	'iScroll Tablet
	Call asHTMLiScrollScript(70, 0)
ElseIf cfEqDeviceType(G_CON_DEVICE_IPHONE) Then
	'iScroll SmartPhone
	Call asHTMLiScrollScript(45, 0)
End If%>
</head>

<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化

//ｽﾀｲﾙｼｰﾄを読込
//vColorCd: 0=blue , 1:green , 2:red
function asjSetCss(vColorCd)
{
var jColor
var jhref_blue
var jhref_red
var jhref_green
var jimgTitle
var jimgSub
var jIdx
//色・画像の設定
	switch(vColorCd){
		case 1:
			jColor = 'green'

			//配色ｾｯﾄﾎﾞﾀﾝﾁｪﾝｼﾞ
			
//			document.imgBlue.src = 'images/select_blue_off.gif';
//			document.imgGreen.src = 'images/select_green_on.gif';
//			document.imgRed.src = 'images/select_red_off.gif';

			//ｱｲｺﾝ画像
//			jimgTitle = 'images/markdot_lawngreen.gif';
//			jimgSub = 'images/markdot_gold.gif';
			break;

		case 2:
			jColor = 'red'

			//配色ｾｯﾄﾎﾞﾀﾝﾁｪﾝｼﾞ
//			document.imgGreen.src = 'images/select_green_off.gif';
//			document.imgBlue.src = 'images/select_blue_off.gif';
//			document.imgRed.src = 'images/select_red_on.gif';
		
			//ｱｲｺﾝ画像
//			jimgTitle = 'images/momo01_z.gif';
//			jimgSub = 'images/chery01_z.gif';
			break;
			
		default:
			jColor = 'blue'
			
			//配色ｾｯﾄﾎﾞﾀﾝﾁｪﾝｼﾞ
//			document.imgGreen.src = 'images/select_green_off.gif';
//			document.imgBlue.src = 'images/select_blue_on.gif';
//			document.imgRed.src = 'images/select_red_off.gif';
		
			//ｱｲｺﾝ画像
//			jimgTitle = 'images/melon.gif';
//			jimgSub = 'images/suika.gif';
			break;
	}

//ﾍｯﾀﾞｰ部分
var element = document.getElementById('divHead'); 
	element.className = jColor;

var element = document.getElementById('divBorder'); 
	element.className = jColor;

//ﾒﾆｭｰ部分
var element = document.getElementById('divMenu');
	element.className = jColor;

var element = document.getElementsByClassName('title');
	for (jIdx=0; jIdx < element.length; jIdx++){
		element[jIdx].className = 'title title_' + jColor;
	}

var element = document.getElementsByClassName('subtitle');
	for (jIdx=0; jIdx < element.length; jIdx++){
		element[jIdx].className = 'subtitle subtitle_' + jColor;
	}

var element = document.getElementsByClassName('menu');
	for (jIdx=0; jIdx < element.length; jIdx++){
		element[jIdx].className = 'menu menu_' + jColor;
	}

/* ※ｱｲｺﾝ画像はとりあえずなしで！

	//ｱｲｺﾝ画像ﾁｪﾝｼﾞ
	if (document.imgTitle[0]){
		for (jIdx=0; jIdx < document.imgTitle.length; jIdx++){
			document.imgTitle[jIdx].src = jimgTitle;
		}
	}else{
		document.imgTitle.src = jimgTitle;
	}
	if (document.imgSubTitle[0]){
		for (jIdx=0; jIdx < document.imgSubTitle.length; jIdx++){
			document.imgSubTitle[jIdx].src = jimgSub;
		}
	}else{
		document.imgSubTitle.src = jimgSub;
	}
*/

}

//発注締状況一覧をポップアップ表示
function ajPopShime(){
    var url = '<%cwStr(LOAD_MAPPATH_2)%>' + '/food/juchu/tjf370';
    window.open(url,'subWindow');
}

//-->
</script>

<body onLoad="asjSetCss(0);setTimeout(scrollTo(0,1),100);" onOrientationChange="setTimeout(scrollTo(0,1),100);">
<%If cfEqDeviceType(G_CON_DEVICE_IOS) Then
	'iScrollを用いる
	Call asEditHtml_iScroll()
Else
	'Position-Fixedを用いる
	Call asEditHtml_PositionFixed()
End If%>
</body>
</html>
<%
End Sub
%>

<%
Sub asEditHtml_iScroll()
'************************************************************************
'*  関数名　　　: Sub asEditDefaultHtml_iScroll() 
'*  機能概要　　: HTML表示(iScroll)
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.10.17 新規作成 by 神田
'************************************************************************
%>
<%'***** ﾍｯﾀﾞｰ部 **************************%>
<div id="header">
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%" style="margin:0px; padding:0px;">
	<tr>
		<td id="divHead">
			<div id="divHeadHeight">
			<table>
				<%Call asMakeHead()%>
			</div>
		</td>
	</tr>
	<tr><td id="divBorder" style="font-size:1pt;">&nbsp;
	</td></tr>
	</table>
</div>
<%'***** 明細部 ***************************%>
<div id="wrapper">
	<div id="scroller">
		<div align="left" valign="top" id="divMenu">
		<%Call asMakeMenu()%>
		</div>
	</div>
</div>

<%'***** ﾌｯﾀｰ部(なし) ***************************%>
<div id="footer">
</div>

<%
End Sub
%>

<%
Sub asEditHtml_PositionFixed()
'************************************************************************
'*  関数名　　　: Sub asEditHtml_PositionFixed() 
'*  機能概要　　: HTML表示(Position-Fixed)
'*  引数　　　　: 無し
'*  備考　　　　:
'*  更新履歴　　: Rev 11.10.17 新規作成 by 神田
'************************************************************************
Dim xHeight

	If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then
		xHeight = "80px"
	Else
		xHeight = "45px"
	End If
%>
<%'***** ﾍｯﾀﾞｰ部 **************************%>
<div id="header" style="z-index:3; position:fixed; top:0px; left:0px; height:<%= xHeight %>;">
<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%" style="margin:0px; padding:0px;">
<tr>
	<td id="divHead">
		<%Call asMakeHead()%>
	</td>
</tr>
<tr><td id="divBorder" style="font-size:1pt;">&nbsp;
</td></tr>
</table>
</div>

<%'***** 明細部 ***************************%>
<div style="z-index:2;">
	<div style="height:<%= xHeight %>;"></div>
	<div>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%" style="margin:0px; padding:0px;">
		<tr>
			<td align="left" valign="top" id="divMenu">
			<%Call asMakeMenu()%>
			</td>
		</tr>
	</table>
	</div>
</div>
<%
End Sub
%>

<%
Sub asMakeHead()
'************************************************************************
'*　関数名　　: Sub asMakeHead()
'*　版数　　　: 001
'*　機能概要　: html表示(ﾍｯﾀﾞｰ部)
'*　引数　　　: 無し
'*　戻り値　　: 無し
'*　備考　　　:
'*　更新履歴　: 2011/02/04 Ver 001 版数を001とする by 神田
'*            : Rev 18.2.2 No.17_075 発注締状況表示機能の改修(s-796) by 吉村み 
'************************************************************************
Dim xPosition
	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾀﾌﾞﾚｯﾄ
		xPosition = "middle"
	Else
		'SmartPhone
		xPosition = "top"
	End If
%>
<table width="100%" height="100%" cellspacing="0" cellpadding="0" border="0" align="center">
<tr>
	<td width="5px"></td>
	<td>
	<%'◆ﾀｲﾄﾙ部◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆%>
		<table width="100%" height="100%" cellspacing="0" cellpadding="0" border="0" align="center">
		<tr>
			<td valign="<%=xPosition%>" align="left" width="<%=apstrTopBtn_width%>px">
				<div id="divCloseBtn" class="topbtn">
					<canvas id="canvasTopBtn" width="<%=apstrTopBtn_width%>px" height="<%=apstrTopBtn_height%>px"></canvas>
					<font class="topbtn_name" onclick="document.frmTop.submit();">トップ</font>
					<script>
					<!--
					cfArrowBoxFill("canvasTopBtn", <%=apstrTopBtn_width%>, <%=apstrTopBtn_height%>, <%=apstrTopBtn_arrow%>, 4, "left");
					cfArrowBoxStroke("canvasTopBtn", <%=apstrTopBtn_width%>, <%=apstrTopBtn_height%>, <%=apstrTopBtn_arrow%>, 4, "left", "black");
					-->
					</script>
				</div>
			</td>
			<td valign="middle" align="left">
				<table width="100%" height="auto" align="left" cellspacing="0" cellpadding="0" border="0">
				<%If apstrTitle1 <> "&nbsp;" Then%>
				<tr>
					<td align="center"><font class="usertitle"><%=apstrTitle1%></font></td>
				</tr>
				<%End If%>
				<tr>
					<td align="center"><font class="username"><%=apstrComName%></font><font class="usertitle"><%=apstrTitle2%></font></td>
				</tr>
				</table>
			</td>
			<td valign="top" align="right" width="15%">
                <table>
                    <tr>
				        <td><img class="aspitlogo" src="images/imgAspitLogo.gif" width="120" height="44"></td>
                    </tr>
                    <%'仕入先ログオンの場合、「発注締状況」ボタンを表示%>
                    <%If Cstr(Session("WK_ComType")) = CON_SIIRE Then%>
                        <tr>
                            <td><input type="button" value="発注締状況" style="background-color:orange;" onclick="ajPopShime();"/></td>
                        </tr>
                    <%End If%>
                </table>
			</td>
		</tr>
		</table>
	</td>
</tr>
<%'*** ﾄｯﾌﾟに戻る ***%>
<form action="<%=Application("Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
</form>
</table>
<%
End Sub
%>

<%
Sub asMakeMenu()
'************************************************************************
'*　関数名　　: Sub asMakeMenu()
'*　版数　　　: 001
'*　機能概要　: html表示(ﾒﾆｭｰ部)
'*　引数　　　: 無し
'*　戻り値　　: 無し
'*　備考　　　:
'*　更新履歴　: 2011/02/04 Ver 001 版数を001とする by 神田 
'************************************************************************
Dim xIdx		'ｶｳﾝﾀ
Dim xIdx2		'ｶｳﾝﾀ
Dim xMenuId		'控ﾒﾆｭｰID
Dim xSabuId		'控ｻﾌﾞﾒﾆｭｰID
Dim xCnt		'ﾀｲﾄﾙｶｳﾝﾀ
Dim xColSpan	'ﾎﾞﾀﾝのRowSpan
Dim xClassNm	'class名
Dim xBtnWidth	'各ﾒﾆｭｰﾎﾞﾀﾝの幅

xMenuId = 0
xSabuId = 0
xCnt	= 0

xBtnWidth = 100/apintBtnCntRow
%>
<table width="100%" cellspacing="0" cellpadding="0" border="0" align="center">
<%'◆ﾎﾞﾀﾝ処理◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆%>
<tr>
	<td>&nbsp;
	<%'今のところ色切替は使用しない delete 2011/05/09%>
	<!--
		<table width="95%" align="center" border="0" cellspacing="1" cellpadding="2">
		<tr><td align="right">
			<img class="select" name="imgBlue"  src="images/select_blue_off.gif"  onclick="asjSetCss(0);" width="40" height="15">
			<img class="select" name="imgGreen" src="images/select_green_off.gif" onclick="asjSetCss(1);" width="40" height="15">
			<img class="select" name="imgRed"   src="images/select_red_off.gif"   onclick="asjSetCss(2);" width="40" height="15">
		</td></tr>
		</table>
	-->
	</td>
</tr>
<%'▼ﾙｰﾌﾟ開始%>
<%For xIdx = 0 To Ubound(apstrMenu,2)%>
	<%'ﾒﾆｭｰIDが違ってたら%>
	<%If Cint(apstrMenu(P_CON_MENUID,xIdx)) <> xMenuId Then%>
<tr>
	<td id="tblHeader<%=apstrMenu(P_CON_MENUID,xIdx)%>">
	<table class="flame" width="90%" height="100%" align="center" cellspacing="0" cellpadding="0">
		<tr>
			<td class="title">&nbsp;
				<!--
				<img class="mark" name="imgTitle" src="images/point/point_green.gif" width="15px" height="15px">
				-->
				<%=apstrMenu(P_CON_MENUNAME,xIdx)%>
			</td>
		</tr>
		<%xCnt = 0%>
	<%End If%>
	
	<%'(ﾒﾆｭｰID or ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰIDがちがってたら) And ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰ名称が存在する時%>
	<%If (Cint(apstrMenu(P_CON_MENUID,xIdx)) <> xMenuId Or Cint(apstrMenu(P_CON_SUBMENUID,xIdx)) <> xSabuId) And Cstr(apstrMenu(P_CON_SUBMENUNAME,xIdx)) <> "" Then%>
		<tr>
			<td class="subtitle">&nbsp;&nbsp;&nbsp;&nbsp;
				<!--
				<img class="mark" name="imgSubTitle" src="images/point/point_orange.gif" width="15px" height="15px">
				-->
				<%=apstrMenu(P_CON_SUBMENUNAME,xIdx)%>
			</td>
		</tr>
		<%xCnt = 0%>
	<%End If%>

	<%If xCnt = 0 Then%>
		<tr>
			<td class="menu">
				<table width="100%" height="100%" cellpadding="0" cellspacing="0">
				<tr>
	<%End If%>
		<%If apintBtnCntRow <> 1 And xCnt <> 0 Then%>
				</td>
				<td class="menuline">
				</td>
		<%End If%>
				<td width="<%=xBtnWidth%>%">
					<table width="100%" height="100%" cellpadding="0" cellspacing="0" border="0"
					 onclick="top.location.href='<%=apstrMenu(P_CON_LINKURL,xIdx)%>'">
						<tr>
							<td width="10%" align="left"></td>
							<td width="80%" align="center" class="menufont">
							<%If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then%>
								<%=Replace(apstrMenu(P_CON_TITLE,xIdx),"　","&nbsp;&nbsp;")%>
							<%Else%>
								<%=apstrMenu(P_CON_TITLE,xIdx)%>
							<%End If%>
							</td>
							<td width="10%" align="center">
								<img class="mark_next" src="images/mark_next.gif" width="40" height="40">
							</td>
						</tr>
					</table>
			<%If apstrMenu(P_CON_BREAKFLG,xIdx) = 1 Or xIdx = Ubound(apstrMenu,2) Then%>
				<%Do Until xCnt > apintBtnCntRow - 2%>
				</td>
				<td class="menuline">
				</td>
				<td width="<%=xBtnWidth%>%">
					<table width="100%" height="100%" cellpadding="0" cellspacing="0" border="0">
						<tr>
							<td width="10%" align="left"></td>
							<td width="80%" align="center" class="menufont">&nbsp;</td>
							<td width="10%" align="center">&nbsp;</td>
						</tr>
					</table>
				<%xCnt = xCnt + 1
				  Loop%>
			<%End If%>
	<%If xCnt = apintBtnCntRow - 1 Then%>
				</td></tr>
				</table>
			</td>
		</tr>
		<%If apstrMenu(P_CON_BOTTOMFLG,xIdx) = 1 Then%>
	</table>
	</td>
</tr>
<tr>
	<td>&nbsp;</td>
</tr>
		<%End If%>
	<%End If%>
<%xCnt = xCnt + 1
  If xCnt > apintBtnCntRow - 1 Then
	xCnt = 0
  End If
  xMenuId = Cint(apstrMenu(P_CON_MENUID,xIdx))
  xSabuId = Cint(apstrMenu(P_CON_SUBMENUID,xIdx))%>
<%Next%>
<%'▲ﾙｰﾌﾟ終了%>
</table>
<%
End Sub
%>

<%
Sub asDisplayMsg(vMsgCd)
'************************************************************************
'*　関数名　　: asDisplayMsg() 
'*　版数　　　: 001
'*　機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*　引数　　　: vMsgCd:ﾒｯｾｰｼﾞCD
'*　戻り値　　: 無し
'*　備考　　　:
'*　更新履歴　: 2011/02/04 Ver 001 版数を001とする by 神田
'************************************************************************
Dim xMsg	'ﾒｯｾｰｼﾞ
Dim xMsgHeight
Dim xErrImgUrl

	Select Case vMsgCd
		Case SQL_DATA_NONE
			xMsg = "ご利用の端末で表示できるメニューがありません(管理者に問い合わせてください)"
		Case SQL_NG
			xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select

	If cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		xErrImgUrl = "images/menu_ipad.jpg"
		xMsgHeight = "-100"
	ElseIf cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		xErrImgUrl = "images/menu_iphone.jpg"
		xMsgHeight = "-30"
	End If
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no" />
<title>ＡＳＰＩＴ管理用メニュー</title>
<%If cfEqDeviceType(G_CON_DEVICE_TABLET) Then%>
<link rel="StyleSheet" type="text/css" href="ss_ipad.css">
<%Else%>
<link rel="StyleSheet" type="text/css" href="ss_iphone.css">
<%End If%>
<script src="../common/javascript/jquery.js"></script>
<script src="../common/javascript/tablet.js"></script>
</head>

<body>
<div id="divHead">
<%'◆ﾀｲﾄﾙ部◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆%>
	<table width="100%" height="100%" cellspacing="0" cellpadding="0" border="0" align="center">
	<tr>
		<td width="10px"></td>
		<td valign="top" align="left">

			<div id="divCloseBtn" class="topbtn">
				<canvas id="canvasTopBtn" width="<%=apstrTopBtn_width%>px" height="<%=apstrTopBtn_height%>px"></canvas>
				<font class="topbtn_name" onclick="document.frmTop.submit();">トップ</font>
				<script>
				<!--
				cfArrowBoxFill("canvasTopBtn", <%=apstrTopBtn_width%>, <%=apstrTopBtn_height%>, <%=apstrTopBtn_arrow%>, 4, "left");
				cfArrowBoxStroke("canvasTopBtn", <%=apstrTopBtn_width%>, <%=apstrTopBtn_height%>, <%=apstrTopBtn_arrow%>, 4, "left", "black");
				-->
				</script>
			</div>
		</td>
	</tr>
	</table>
	<%'*** ﾄｯﾌﾟに戻る ***%>
	<form action="<%=Application("Portal")%>" method="POST" name="frmTop" target="_parent" onsubmit="return false">
	</form>
</div>
<div id="divErrMenu">
	<table height="100%" width="100%">
	<%'◆表示するﾒｯｾｰｼﾞ◆◆◆◆◆◆◆◆◆◆◆◆%>
	<tr align="center">
		<td align="center">
			<font style="color:red;font-weight:bold;position:relative;top:<%=xMsgHeight%>px;"><%=xMsg%></font>
		</td>
	</tr>
	</table>
</div>
</body>
</html>
<%
End sub
%>

<%
Sub asHTMLiScrollScript(xHeaderHeight, xFooterHeight)
'************************************************************************
'*  関数名　　: Sub asHTMLiScrollScript()
'*  機能概要　: iScroll利用画面用のスクリプトを作成(menu_tablet用)
'*  引数　　　: xHeaderHeight : ヘッダの高さ(px)
'*	　　　　　: xFooterHeight : フッタの高さ(px)
'*  備考　　　:
'*  更新履歴　: Rev 11.10.17 新規作成 by 神田
'************************************************************************
%>
<script src="../common/javascript/iscrollv4.js?v4"></script>
<script Language="JavaScript">
<!--
var myScroll;
function loaded() {
    myScroll = new iScroll('wrapper', {hScroll:false, hScrollbar:false});
}
document.addEventListener('touchmove', function (e) { e.preventDefault(); }, false);
document.addEventListener('DOMContentLoaded', loaded, false);

$(function(){
	//iscroll時textboxｶｰｿﾙの挙動がおかしいため、textbox以外touch時にﾌｫｰｶｽ外す処理を追加
	$('#wrapper').bind('touchstart', function(e) {
		$('#wrapper').find('input[type="number"],input[type="text"]').each(function(i) {
			this.blur();
		});
	});
})

//初期表示させるScroll高さ
//※使用しない※
function asSetDefaultScroll(){

var element = '#tblHeader<%= Request("MenuId") %>'
	alert(element);
	alert($(element).offset().top);
var jScrollHeight = -1 * ($(element).offset().top - <%=xHeaderHeight%> - 40);
	alert(jScrollHeight);

	myScroll.scrollTo(0,jScrollHeight,'0')
}

//-->
</script>
<style type="text/css" media="all">
#header {
	position:absolute; z-index:2;
	top:0; left:0;
    width: 100%;
    height: <%= xHeaderHeight%>px;
    padding:0;
    vertical-align:middle;
}
#wrapper {
	position:absolute; z-index:1;
	top:<%= xHeaderHeight%>px; bottom:<%= xFooterHeight%>px; left:0;
    //position:relative;  /* On older OS versions "position" and "z-index" must be defined (absolute | relative), */
    z-index:1;          /* it seems that recent webkit is less picky and works anyway. */
    width:100%;
    overflow:auto;
    //overflow:hidden;
}
#scroller {
	position:absolute; z-index:1;
    width:100%;
    //float:left;
    padding:0;
}
#footer {
	position:absolute; z-index:2;
	bottom:0; left:0;
    width: 100%;
    height: <%= xFooterHeight%>px;
    padding: 0;
}
</style>
<%
End Sub
%>