<%@ Language=VBScript %>
<!-- Rev 22.2.22 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common_t/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : 2001/01/29 Ver 001 初期登録  by sidou 
'*              : 2001/04/17 Ver 003 METAﾀｸﾞ追加　by 林田
'*              : 2001/09/11 Ver 004 全面改訂  by 山村
'*              : 2004/01/08 Rev 4.1.8 仕入先ﾒﾆｭｰで発注締ステータスのポップアップを表示するように修正  by 山村
'*              : 2004/02/25 Rev 4.2.25 メニュー表示制御  by 山村
'*              : 2007/08/31 Rev 7.8.31 個別メニュー対応  by 大庭
'*              : 2009/01/16 Rev 9.1.16 FDB対応  by M.Iiduka
'*              : 2009/04/06 Rev 9.4.6  メーカー対応  by 土井
'*              : 2009/09/09 Rev 9.9.9 ポータル再作成  by 大庭
'*              : 2009/12/14 Rev 9.12.14 企業、仕入先選択時は選択企業を保持しないように修正  by 山村
'*              : 2011/02/07 Rev 11.2.7 iPad/iPhone対応 by 神田
'*              : Rev 11.9.8 Android対応 by 神田
'*              : Rev 11.10.17 ﾏﾙﾁ端末対応(ﾒﾆｭｰIDを引き継ぐ) by 神田
'*              : Rev 12.1.16 common/include.asp → common_t/include.asp および
'*              :      csSessionSetLogonDevice → csSessionSetLogonDevice_t および
'*              :      cfEqDeviceType()関数の導入 by 吉村
'*              : Rev 12.9.25 ページタイトル変更 by 鈴木
'*              : Rev 13.9.4 セッションチェック処理追加 by 鈴木
'*              : Rev 14.5.7 メニュー定義の表示順が大きい値から始まる場合に表示がおかしくなるバグ修正 by 鈴木
'*              : Rev 14.6.9 仕入先発注の場合、gjf120を開かないよう修正 by 鈴木
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'*              : Rev 17.12.20 No.17_075 発注締状況表示機能の改修(s-796) by 吉村み
'*              : Rev 18.9.20  No.18_014 ポータル改善対応 by 鈴木
'*              : Rev 20.8.17  No.33 【インテック様案件】メニュー刷新に伴うリダイレクト処理追加（s-982） by 鈴木
'*              : Rev22.2.22 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by tamura
'************************************************************************
%>
<html>
<head>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>ＡＳＰＩＴ管理用メニュー</title>
</head>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%
	Dim	agstrFraTop
	Dim	agstrFraContents 
	Dim agstrFraMenu
	Dim	agstrFraBottom 
	Dim	agstrAppPortal 
	Dim agKobetsuMenuFlg

	Application("Food_To_Portal") = "../" & Application("Portal")
	Session("DB_CONNECTSTRING_MSSQL") = DB_CONNECTSTRING_MSSQL

	call Main

Sub Main()
    
    '--------------------------------------------------
    ' セッション処理
    '--------------------------------------------------
    'セッションチェック
    agstrMultiDeviceFlag = "1"
    If Not cfValidateSessionAndRedirectLogon(Nothing) Then
        Exit Sub 'リダイレクトされたので終了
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
	'企業・業者区分(企業:3,業者2)
	if Request("hidType")<>"" then
		Session("hidType")=Request("hidType")
	end if
	'ワーク用利用者区分設定
	if Request("hidMenuType")="" then
		Session("WK_ComType") = Session("ComType")
	else
		Session("WK_ComType") = Request("hidMenuType")
	end if
	
	'ワーク用コード/名称設定
	if cstr(Session("ComType")) <> CON_ASPIT then
		Session("WK_ComCD") = Session("ComCD")
		Session("WK_ComName") = Session("ComName")
		Session("WK_BrcCD") = Session("BrcCD")
		if isNull(Session("BrcName")) then
		    Session("WK_BrcName") = ""
		else
		    Session("WK_BrcName") = Session("BrcName")
		end if 
	end if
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
    ' 画面表示 or リダイレクト
    '-----------------------------------------------
	Dim xRedirectUrl
	'iPad/iPhone使用時はTOP画面へ遷移
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Or cfEqDeviceType(G_CON_DEVICE_TABLET) Then
		'ﾕｰｻﾞﾛｸﾞｵﾝ or (管理者ﾛｸﾞｵﾝ and 企業を選択) 時にﾀﾌﾞﾚｯﾄ用ﾒﾆｭｰへ遷移
		If Cstr(Session("ComType")) <> CON_ASPIT Or _
				(Cstr(Session("ComType")) = CON_ASPIT And Request("hidMenuType") <> "" And Request("hidMenuType") <> CON_ASPIT) Then
			xRedirectUrl = "/" & PORTAL_TOP_URL & "/index"
			If Request("MenuId") <> "" Then
				xRedirectUrl = xRedirectUrl & "/MenuId:" & Request("MenuId")
			End If
			Response.Redirect (xRedirectUrl)
			Exit Sub
		End If
	End If
	
	'9.9.9 edit 個別ﾒﾆｭｰはかならずチェック （※ここがコメントアウトされているため、Session("MenuType")は廃止と扱うことにする Rev 17.11.27 No.17_034 PHPログオン対応）
	'個別ﾒﾆｭｰﾏｽﾀﾁｪｯｸ 
	if Cint(Session("ComType")) <> 1 then 'and Cint(Session("MenuType")) = 1 then
		if afMenuCheck = false then
			exit sub
		end if 
	else
		agKobetsuMenuFlg = 0
	end if
	
	if agKobetsuMenuFlg = 1 then
		Call asKobetsuHtml
	else
		'【TODO】PHPメニュー画面の準備完了後、こちらに変更
		call asEditHtml
		'xRedirectUrl = LOAD_MAPPATH_2 & "/portal/menu/index"
		'xRedirectUrl = xRedirectUrl & "?hidMenuType=" & Session("WK_ComType")
		'xRedirectUrl = xRedirectUrl & "&MenuId=" & Request("MenuId")
		'Response.Redirect(xRedirectUrl)
		'Exit Sub
	end if
	'9.9.9 edit end
end sub
	
sub asEditHtml
'************************************************************************
'*  関数名　	  : asEditHtml
'*  版数　　　　　: 001
'*  機能概要　　　: 画面分割
'*  備考　　　　　: 
'************************************************************************
	'画面分割
%>
	<frameset rows="65,*" BORDER="0" frameborder="0" frameborder="YES" border="0" framespacing="0" rows="*">
  		<frame name="hed" src="hed.asp?MenuId=<%=Request("MenuId")%>" scrolling="no"  marginheight="5px" marginwidth="5px">
		<frameset cols="175,*" BORDER="0" frameborder="0">
			<frame name="contents" src="contents.asp?MenuId=<%=Request.QueryString("MenuId")%>&hidMenuType=<%Request.QueryString("hidMenuType")%>&hidDisptype=<%=Request.QueryString("hidDisptype")%>" target="main" marginheight="0px" marginwidth="0px" scrolling=auto>
  			<frame name="main" src="menu.asp?MenuId=<%=Request.QueryString("MenuId")%>&hidDisptype=<%=Request.QueryString("hidDisptype")%>" marginheight="0px" marginwidth="5px">
  		</frameset>
	</frameset>
</html>
<%
end sub
%>
<%
sub asKobetsuHtml
'************************************************************************
'*  関数名　	  : asKobetsuHtml
'*  版数　　　　　: 001
'*  機能概要　　　: 画面分割（個別メニュー使用時）
'*  備考　　　　　: 
'*  更新履歴　　　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'*          　　　: Rev22.2.22 No.213 ポケットフーズ様専用画面ブラウザ対応（s-1090）by tamura
'************************************************************************
    'TOP画面でメニュー指定での遷移の場合、セッションに保持しているメニューIDを上書き
    If Trim(CStr(Request("MenuId"))) <> "" Then
        Session("sesMenuCd") = Trim(CStr(Request("MenuId")))
    End If
%>
	<frameset rows="135,*,45" BORDER="1" frameborder="1" frameborder="YES" border="0" framespacing="0" rows="*">
  		<frame name="hed" src="<%=agstrFraTop%>" scrolling="no"  marginheight="0px" marginwidth="0px">
		<frameset cols="180,*" BORDER="1" frameborder="1">
			<frame name="contents" src="<%=agstrFraContents%>?hidFraMenu=<%=agstrFraMenu%>" target="main" marginheight="0px" marginwidth="0px"  scrolling=auto>
  			<frame name="main" src="null.asp" marginheight="5px" marginwidth="5px">
  		</frameset>
  		<frame name="bottom" src="<%=agstrFraBottom%>" marginheight="0px" marginwidth="5px">
	</frameset>
	</html>

<%
end sub
%>
<% 
function afMenuCheck
'************************************************************************
'*  関数名　	  : afMenuCheck
'*  版数　　　　　: 001
'*  機能概要　　　: M_個別メニューよりデータ取得
'*  備考　　　　　: 
'*  更新履歴　　　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xResult
Dim xstrMenu()
Dim xCnt
Dim xIdx

	afMenuCheck = false

on error resume next
	
	xSql = "select FRAME_TOP,FRAME_CONTENTS,FRAME_MENU,FRAME_BOTTOM "
	xSql = xSql & " from M_個別ﾒﾆｭｰ "
	xSql = xSql & " where (企業CD = " &  Session("ComCD") 
	xSql = xSql & "   and ﾕｰｻﾞID = '" &  Session("LogonID") & "')"		
	xSql = xSql & "  or   (企業CD = " &  Session("ComCD") 
	xSql = xSql & "   and ﾕｰｻﾞID = '0')"
	xSql = xSql & " order by ﾕｰｻﾞID"
	
	xResult = cfMkArraySearchData(xSql,xCnt,xstrMenu,true)
	select case xResult
	case SQL_DATA_NONE
		agKobetsuMenuFlg=0
	case SQL_NG
	call csOutputLogTxt(err.number, "afMenuCheck(default.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		asErrHtml(99)
		exit function
	case SQL_SUCCESS
		if xCnt > 1 then
			xIdx = 1
		else 
			xIdx = 0
		end if
		agstrFraTop = xstrMenu(0,xIdx)
		agstrFraContents = xstrMenu(1,xIdx)
		agstrFraMenu = xstrMenu(2,xIdx)
		agstrFraBottom = xstrMenu(3,xIdx)
		
		agKobetsuMenuFlg=1
		
	end select		
	 	
	afMenuCheck = true

end function
%>

<%
sub asErrHtml(xMsgCd)
'************************************************************************
'*  関数名　　: asErrHtml() 
'*  版数　　　: 001
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: xMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/08/31 Rev 7.8.31 新規作成  by 大庭
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case xMsgCd
	case 0
		apstrMsg = "マスタに必要なデータがありませんでした(管理者に問い合わせてください)"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
%>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis">
<style type="text/css"><!--td,th {'ＭＳ Ｐゴシック';font-size:12pt;}--></style>
<!--<META NAME="GENERATOR" Content="UNISYS Bizaction 2.0">-->
<base target="contents">
</head>
<body bgcolor=PaleGoldenrod >
	<table CELLSPACING="0" CELLPADDING="0" align="center" height="60%" width="100%">
	<tr align="center">
		<td NOWRAP align="center" valign="bottom">
			<font color="red">
				<strong><%=apstrMsg%></strong>
			</font>
		</td>
	</tr>
	<tr align="center" height="20px"><td></td></tr>	
	<tr align="center">
		<td NOWRAP align="center" valign="top">
			<input type="button" onclick="frmTop.submit();" value="トップページへ戻る" id=button1 name=button1>
		</td>
	</tr>
	</table>
	<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmTop" onsubmit="return false" target="_top">
	</form>
</body>
	
</html>
<% 

End sub
%>