<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../common/include.asp"-->
<!--#INCLUDE FILE="javascript.asp"-->
<!--#INCLUDE FILE="../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : menu.asp
'*  機能概要    : コマンド画面を表示
'*  備考        :
'*  更新履歴    : 2001/09/11 Ver 002 全面改訂  by 山村
'*              : 2009/01/16 Rev 9.1.16 FDB対応  by M.Iiduka
'*              : 2009/04/06 Rev 9.4.6  メーカー対応  by 土井
'*              : 2009/09/09 Rev 9.9.9 ポータル再作成  by 大庭
'*              : 2009/12/14 Rev 9.12.14 企業、仕入先選択時は選択企業を保持しないように修正  by 山村
'*              : 2011/02/07 Rev 11.2.7 iPad/iPhone対応 by 神田
'*              : Rev 13.9.4 セッションチェック処理追加 by 鈴木
'*              : Rev 14.5.7 メニュー定義の表示順が大きい値から始まる場合に表示がおかしくなるバグ修正 by 鈴木
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
%>
<html>
<head>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
<base target="_top">
</head>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

var subWin;
//ｻﾌﾞｳｨﾝﾄﾞｳのｸﾛｰｽﾞ
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}
//-->
</script>
<script language="JavaScript1.2" fptype="dynamicanimation" src="../common/animate.js">
</script>
<%
	Dim agstrMenuTitle()
	Dim agstrTitle()
	Dim agstrShiiresakiNm
	Dim agstrShiiresakiCD
	Dim agstrEigyoCD
	Dim agstrEigyoNm
	Dim agstrKigyoCD
	Dim agstrKigyoNm
	Dim aglngTenpoCD
	Dim agstrTenpoNm
	Dim agintType
	Dim agMenuId
	Dim agstrMakerCD
	Dim agstrMakerNm
	
	call Main
%>

<%
Sub Main()
	
    '--------------------------------------------------
    ' セッション処理
    '--------------------------------------------------
    'セッションチェック
    agstrMultiDeviceFlag = "1"
    If Not cfSessionChk() Then
        Exit Sub 'リダイレクトされたので終了
    End If
    
    '-----------------------------------------------
    ' セッションのワーク値セットを含む変数初期化処理
    '-----------------------------------------------
	if Request("MenuId")="" and Session("MenuId")<>"" then
		if Session("MenuId")="0" then
			agMenuId=""
		else
			agMenuId=Session("MenuId")
		end if
	else
		if Request("MenuId")="0" then
			agMenuId=""
		else
			agMenuId=Request("MenuId")
		end if
		Session("MenuId")=Request("MenuId")
		Call csUpdateSessionMenuId()
	end if
	
	select case cstr(Session("hidType"))
	case CON_SIIRE
		agstrShiiresakiCD = Session("WK_ComCD")
		agstrShiiresakiNm = Session("WK_ComName")
		agstrEigyoCD = Session("WK_BrcCD")
		agstrEigyoNm = Session("WK_BrcName")
		if isNUll(agstrEigyoNm) then
			Session("WK_BrcName")=""
			agstrEigyoNm =""
		end if
	case CON_HONBU,CON_TENPO
		agstrKigyoCD = Session("WK_ComCD")
		agstrKigyoNm = Session("WK_ComName")
		aglngTenpoCD = Session("WK_BrcCD")
		agstrTenpoNm = Session("WK_BrcName")
		agintType = Session("WK_Kbn")
	case CON_MAKERKBN
		agstrMakerCD = Session("WK_ComCD")
		agstrMakerNm = Session("WK_ComName")
	end select
	if Not(afGetMenuTitle()) then
		exit sub
	end if
	
	call asArraySet
	call asEditHTML
	
end Sub
%>

<%
sub asArraySet()
'************************************************************************
'*  関数名　　: asArraySet() 
'*  機能概要　: メニュー作成用テーブル作成
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2001/09/11 Ver 001 版数を001とする  by yamamura
'*            : Rev 14.5.7 メニュー定義の表示順が大きい値から始まる場合に表示がおかしくなるバグ修正 by 鈴木
'************************************************************************
Dim xIdx			'ｶｳﾝﾀ
Dim xIdx2			'ｶｳﾝﾀ
Dim xMenuIdx		'ｶｳﾝﾀ
Dim apMenuID		'控ﾒﾆｭｰID
Dim apSubMenuID		'控subﾒﾆｭｰID
Dim apID			'控ID
Dim xDiskNoShift	'表示順シフト

	'変数初期化
	apMenuID=0
	apSubMenuID=0
	xIdx2=0
	xDiskNoShift=0
	
	'メニュー作成用テーブル作成	
	for xIdx=0 to ubound(agstrTitle,2)
		redim preserve agstrMenuTitle(5,xIdx2)
		'ﾒﾆｭｰID,ｻﾌﾞﾒﾆｭｰIDでｷｰﾌﾞﾚｲｸ
		if ccur(apSubMenuID)<>ccur(agstrTitle(0,xIdx)) or ccur(apMenuID)<>ccur(agstrTitle(7,xIdx)) then
			'列が3列以下の場合は列を追加(4列)
			Do until (xIdx2) Mod 4 = 0 or xIdx = 0
				agstrMenuTitle(0,xIdx2)=apID
				xIdx2=xIdx2+1
				redim preserve agstrMenuTitle(5,xIdx2)
			Loop
			'ｻﾌﾞﾒﾆｭｰ単位の表示順初期化
			xMenuIdx=1
			'表示順シフト数を取得(先頭の表示順-1)
			xDiskNoShift = CCur(agstrTitle(1,xIdx))-1
		end if
		'表示順のシフトを実施
		agstrTitle(1,xIdx) = CCur(agstrTitle(1,xIdx)) - xDiskNoShift
		if agMenuId <> "MyMenu" then
			'表示順のチェック（通常ﾒﾆｭｰ）
			Do until int(ccur(xMenuIdx-1)/4)=int((ccur(agstrTitle(1,xIdx))-1)/4)
				'表示順が一致しない場合は空白テーブル追加（横列で空が入る場合は、左につめる）
				agstrMenuTitle(0,xIdx2)=apID
				xIdx2=xIdx2+1
				xMenuIdx=xMenuIdx+1
				redim preserve agstrMenuTitle(5,xIdx2)
			Loop
		else
			'表示順のチェック（ﾏｲﾒﾆｭ）
			Do until ccur(xMenuIdx)=>ccur(agstrTitle(1,xIdx))
				'表示順が一致しない場合は空白テーブル追加（空は空）
				agstrMenuTitle(0,xIdx2)=right("00" & agstrTitle(7,xIdx),3) & right("0" & agstrTitle(0,xIdx),2)	'位置ID
				agstrMenuTitle(4,xIdx2)=agstrTitle(6,xIdx)		'ｻﾌﾞﾒﾆｭｰ名称
				xIdx2=xIdx2+1
				xMenuIdx=xMenuIdx+1
				redim preserve agstrMenuTitle(5,xIdx2)
			Loop
		end if
		'表示順が一致した場合はﾃｰﾌﾞﾙにデータｾｯﾄ
		agstrMenuTitle(0,xIdx2)=right("00" & agstrTitle(7,xIdx),3) & right("0" & agstrTitle(0,xIdx),2)	'位置ID
		agstrMenuTitle(1,xIdx2)=agstrTitle(2,xIdx)		'ﾀｲﾄﾙ
		agstrMenuTitle(2,xIdx2)=agstrTitle(3,xIdx)		'ＵＲＬ
		agstrMenuTitle(3,xIdx2)=agstrTitle(4,xIdx)		'ｺﾒﾝﾄ
		agstrMenuTitle(4,xIdx2)=agstrTitle(6,xIdx)		'ｻﾌﾞﾒﾆｭｰ名称
		agstrMenuTitle(5,xIdx2)=agstrTitle(5,xIdx)		'ASPIT･仕入先･店舗･本部区分
		
		apID=agstrMenuTitle(0,xIdx2)
		apSubMenuID = agstrTitle(0,xIdx)
		apMenuID = agstrTitle(7,xIdx)
		xMenuIdx=xMenuIdx+1
		xIdx2=xIdx2+1
	next
	
	'最終行処理
	Do until (xIdx2) Mod 4 = 0 or xIdx = 0
		redim preserve agstrMenuTitle(5,xIdx2)
		agstrMenuTitle(0,xIdx2)=apID
		xIdx2=xIdx2+1
	Loop
	
end sub
%>

<% 
sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/11 Ver 001 版数を001とする  by yamamura 
'************************************************************************
Dim xIdx		'ｶｳﾝﾀ
Dim xIdx2		'ｶｳﾝﾀ
Dim xMenuIdx	'ｶｳﾝﾀ
Dim apMenuID	'控ﾒﾆｭｰID

%>
<body onunload="asWindowClose();"  background="../images/honbu_wall.gif" topmargin="5px">
<%
	apMenuID=0
	For xIdx=0 to ubound(agstrMenuTitle,2)
		if ccur(apMenuID)<>ccur(agstrMenuTitle(0,xIdx)) then
			if xIdx<>0 then
			%></tr><%
			end if
%>
	<table width="100%" height="8"  background="../images/honbu_wall.gif" border=0>
	<tr bgcolor=MediumBlue nowrap>
	    <td width="100%" colspan=5>
	<a name=<%=agstrMenuTitle(0,xIdx)%>></a>
			<b><font color=white><%=agstrMenuTitle(4,xIdx)%></font></b></td></tr>
<%
			if ccur(agstrMenuTitle(5,xIdx))=1 and cstr(agstrMenuTitle(0,xIdx)) = "00102" then
				Call asEditGrp(CON_HONBU)
			elseif ccur(agstrMenuTitle(5,xIdx))=1 and cstr(agstrMenuTitle(0,xIdx)) = "00103" then
				Call asEditGrp(CON_SIIRE)
			'ADD Rev 9.4.6 by doi
			elseif ccur(agstrMenuTitle(5,xIdx))=1 and cstr(agstrMenuTitle(0,xIdx)) = "00104" then
				Call asEditGrp(CON_MAKERKBN)
			end if
%>
	<tr bgcolor="" nowrap>
<%
			apMenuID = agstrMenuTitle(0,xIdx)
			xIdx2=1
		end if
		if xIdx2=1 and xIdx <> 0 then
%>	
	</tr>
	<tr nowrap><%
		end if
		if xIdx2=1 then
%>		<td width="4%"></td><%
		end if
%>
		<td width="24%" >
		<table width="100%" background="../images/honbu_wall.gif">
		<tr><td>
			<a href="<%=agstrMenuTitle(2,xIdx)%>" onMouseOver="window.status='<%=agstrMenuTitle(3,xIdx)%>';return true">
			<p dynamicanimation="fpAnimformatRolloverFP1" 
			fprolloverstyle="background-color:yellow; background-attachment: fixed; background-repeat: repeat; text-decoration: NONE" 
			onmouseover="rollIn(this)" onmouseout="rollOut(this)" language="Javascript1.2">
			<font color="black"><%=agstrMenuTitle(1,xIdx)%></font></p></a></td></tr></table></td>
<%
		xIdx2=xIdx2+1
		if xIdx2>4 then	xIdx2=1
	next
%>
	</tr></table>
	<form name="frmMaster" action="" method="post" target="_parent"></form>
<%If Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPAD And Cstr(Trim(Session("LogonDevice"))) <> G_CON_IPHONE Then%>
<!--iPad/iPhoneの場合は空白除去-->
	<table width="100%" height="90%"><tr><td></td></tr></table>
<%End If%>
</body>

</html>
<%
end sub
%>

<% 
function afGetMenuTitle()
'************************************************************************
'*  関数名    : afGetMenuTitle() 
'*  機能概要  : ﾒﾆｭｰ定義ﾃﾞｰﾀの取得
'*  引数      : なし
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴  : 2001/09/11 Ver 001 版数を001とする  by yamamura 
'*            : 2009/01/16 Rev 9.1.16 FDB対応  by M.Iiduka
'*            : 2009/09/09 Rev 9.9.9 ポータル再作成  by 大庭
'************************************************************************
	Dim xSql		'SQL
	Dim xResult		'検索結果
	Dim xTemp		'Temp
	Dim xTempAry()	'Temp
	Dim xFlg
	
	'Response.Write "企業CD=" & Session("ComCd") & " ﾕｰｻﾞID=" & Session("LogonID") & " GPID=" & Session("WK_ComType") & " agMenuId=" & Session("MenuId") & " DispType=" & Request("hidDispType") & " 企業CD=" & Session("WK_ComCd") & " 店舗CD=" & Session("WK_BrcCd")

	if agMenuId <> "MyMenu" then
		xFlg=1
		if cstr(Session("ComType"))=cstr(CON_ASPIT) then
			xSql = " SELECT * FROM M_ユーザ WHERE 企業CD=" & Session("WK_ComCd") & " AND 店舗CD=" & Session("WK_BrcCd") 
			xResult = cfMkArraySearchData(xSql,xTemp,xTempAry,true)
			if xResult<>SQL_SUCCESS then
				xFlg=0
			end if
		end if

		afGetMenuTitle = false		'戻値初期化
	
		xSql = "SELECT M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID,M_ﾒﾆｭｰ定義.表示順位,M_ﾒﾆｭｰ定義.ﾀｲﾄﾙ"
		xSql = xSql & ",M_ﾒﾆｭｰ定義.LinkURL,M_ﾒﾆｭｰ定義.ｺﾒﾝﾄ,M_ﾒﾆｭｰ定義.GPID"
		xSql = xSql & ",M_ﾒﾆｭｰ定義.ｻﾌﾞｸﾞﾙｰﾌﾟ名称,M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
		'FROM
		xSql = xSql & " FROM M_ﾒﾆｭｰ定義" 
		'JOIN
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_未使用PGﾒﾆｭｰ" 
		xSql = xSql & "            WHERE 企業CD=" & Session("ComCd") 
		xSql = xSql & "            AND ﾕｰｻﾞID='" & Session("LogonID") & "') WK_未使用ﾒﾆｭｰ"
		xSql = xSql & " ON M_ﾒﾆｭｰ定義.GPID=WK_未使用ﾒﾆｭｰ.GPID" 
		xSql = xSql & " AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=WK_未使用ﾒﾆｭｰ.ﾒﾆｭｰID" 
		xSql = xSql & " AND M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID=WK_未使用ﾒﾆｭｰ.ｻﾌﾞﾒﾆｭｰID" 
		xSql = xSql & " AND M_ﾒﾆｭｰ定義.LinkURL=WK_未使用ﾒﾆｭｰ.LinkURL"
		'JOIN
		xSql = xSql & " LEFT JOIN M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ" 
		xSql = xSql & " ON M_ﾒﾆｭｰ定義.ﾒﾆｭｰID=M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号" 
		'WHERE
		xSql = xSql & " WHERE M_ﾒﾆｭｰ定義.GPID = " & Session("WK_ComType")
		xSql = xSql & " AND WK_未使用ﾒﾆｭｰ.ﾒﾆｭｰID Is Null " 
		if agMenuId <> "" then
			xSql = xSql & " AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID = " & agMenuId
		end if
		if cstr(Session("WK_ComType"))<>cstr(CON_ASPIT) AND Request("hidDispType")<>"9" AND xFlg=1 then
			xSql = xSql & " AND M_ﾒﾆｭｰ定義.ﾒﾆｭｰID IN (SELECT ﾒﾆｭｰ番号 FROM M_ユーザ" 
			xSql = xSql & "				INNER JOIN M_ﾒﾆｭｰ管理" 
			xSql = xSql & "				ON M_ユーザ.企業CD=M_ﾒﾆｭｰ管理.企業CD" 
			xSql = xSql & "				AND M_ユーザ.ﾕｰｻﾞID=M_ﾒﾆｭｰ管理.ﾕｰｻﾞID" 
			xSql = xSql & "            WHERE M_ユーザ.企業CD=" & Session("WK_ComCd") 
			xSql = xSql & "            AND M_ユーザ.店舗CD=" & Session("WK_BrcCd") & ")"
		end if
		xSql = xSql & " AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.FDBﾒﾆｭｰﾌﾗｸﾞ,0) <> 1"
		xSql = xSql & " AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.携帯ﾒﾆｭｰﾌﾗｸﾞ,0) <> 1"		'ADD Rev 9.4.6  by doi
		xSql = xSql & " ORDER BY M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順,M_ﾒﾆｭｰ定義.ﾒﾆｭｰID,M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID,M_ﾒﾆｭｰ定義.表示順位" 
	
	
	else
		xSql = " select ｶﾃｺﾞﾘID,表示順,M_ﾒﾆｭｰ定義.ﾀｲﾄﾙ,M_ﾏｲﾒﾆｭｰ設定.LinkURL,M_ﾒﾆｭｰ定義.ｺﾒﾝﾄ,0"
		xSql = xSql & ",ｶﾃｺﾞﾘ名称,0"
		xSql = xSql & " from M_マイメニュー設定"
		xSql = xSql & " INNER JOIN M_ﾒﾆｭｰ定義"
		xSql = xSql & "   ON  M_ﾏｲﾒﾆｭｰ設定.ﾒﾆｭｰID=M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ｻﾌﾞﾒﾆｭｰID=M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID"
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.LinkURL=M_ﾒﾆｭｰ定義.LinkURL"
		xSql = xSql & " LEFT JOIN ("
		xSql = xSql & " select * from M_未使用PGﾒﾆｭｰ where 企業CD=" & Session("ComCd") & " and ユーザID='" & Session("LogonID") & "') TMP"
		xSql = xSql & "   ON  M_ﾏｲﾒﾆｭｰ設定.企業CD=TMP.企業CD"
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ﾕｰｻﾞID=TMP.ﾕｰｻﾞID"
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ﾒﾆｭｰID=TMP.ﾒﾆｭｰID"
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ｻﾌﾞﾒﾆｭｰID=TMP.ｻﾌﾞﾒﾆｭｰID"
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.LinkURL=TMP.LinkURL"
		xSql = xSql & " where M_ﾏｲﾒﾆｭｰ設定.企業CD=" & Session("ComCd") 
		xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ﾕｰｻﾞID='" & Session("LogonID") & "'"
		xSql = xSql & "   AND M_ﾒﾆｭｰ定義.GPID=" & Session("ComType")
		xSql = xSql & "   AND TMP.ﾒﾆｭｰID IS Null"
		if trim(session("ComType")) <> CON_ASPIT THEN
			xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ﾒﾆｭｰID IN ("
			xSql = xSql & " 		select ﾒﾆｭｰ番号 from M_ユーザ  "
			xSql = xSql & " 		inner  join  M_ﾒﾆｭｰ管理"
			xSql = xSql & " 		  on  M_ユーザ.企業CD=M_ﾒﾆｭｰ管理.企業CD"
			xSql = xSql & " 		  AND M_ユーザ.ﾕｰｻﾞID=M_ﾒﾆｭｰ管理.ﾕｰｻﾞID"
			xSql = xSql & " 		where M_ユーザ.企業CD=" & Session("ComCd") & " AND M_ユーザ.店舗CD=" & Session("BrcCd") & ")"
		end if
		xSql = xSql & " order by ｶﾃｺﾞﾘ表示順,ｶﾃｺﾞﾘID,表示順"
	end if
	
	xResult = cfMkArraySearchData(xSql,xTemp,agstrTitle,true)
	
	select case xResult 
	case SQL_DATA_NONE
		call asDisplayMsg(0)
		exit function
	case SQL_NG
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afGetMenuTitle(menu.asp):" & err.Description & "【SQL】" & xSql, "Error","menu")
		exit function
	end select
	
	afGetMenuTitle = True		'戻値設定
	
end function
%>

<%
Sub asEditGrp(ByVal apblnFlg)
'************************************************************************
'*  関数名　　: asEditGrp() 
'*  版数　　　: 001
'*  機能概要　: 企業･仕入先選択行HTML
'*  引数　　　: apblnFlg:企業・業者ﾌﾗｸﾞ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/11 Ver 001 版数を001とする  by yamamura 
'*  　　　　　: 2009/04/06 Rev 9.4.6  メーカー対応　by 土井 
'************************************************************************		
	select case apblnFlg
	case CON_HONBU
	'企業
%>	
	<tr bgcolor="D5F1FF">
		<form name="frmKigyo" method="post" target="_parent">
		<td width="50%" nowrap colspan=3>&nbsp;&nbsp;<a href="javascript:parent.main.asOpenSearchWin(<%=CON_HONBU%>,0);" onMouseOver="window.status='企業・店舗を選択します';return true"><b><font color="#4169e1">企業名：</font></b><font id="KigyoID" color="#4169e1"><%=agstrKigyoNm%></font></a>
			<input type="hidden" name="hidKigyoCD" value=<%=agstrKigyoCD%>>
			<input type="hidden" name="hidKigyoName" value=<%=agstrKigyoNm%>></td>
		<td width="50%" nowrap colspan=2 >&nbsp;&nbsp;<a href="javascript:parent.main.asOpenSearchWin(<%=CON_HONBU%>,1);" onMouseOver="window.status='企業・店舗を選択します';return true"><b><font color="#4169e1">店舗名：</font></b><font id="TenpoID" color="#4169e1"><%=agstrTenpoNm%></font></a>
			<input type="hidden" name="hidTenpoCD" value=<%=aglngTenpoCD%>>
			<input type="hidden" name="hidTenpoName" value=<%=agstrTenpoNm%>>
			<input type="hidden" name="hidTenpoKbn" value=<%=agintType%>></td></form></tr>		
<%
	case CON_SIIRE
	'仕入先
%>
	<tr bgcolor="D5F1FF">
		<form name="frmShiiresaki" method="post" target="_parent">
		<td width="50%" nowrap colspan=3>&nbsp;&nbsp;<a href="javascript:parent.main.asOpenSearchWin(<%=CON_SIIRE%>,0);" onMouseOver="window.status='仕入先・営業所を選択します';return true"><b><font color="#4169e1">仕入先名：</font></b><font id="GyosyaID" color="#4169e1"><%=agstrShiiresakiNm%></font></a>
			<input type="hidden" name="hidShiireCD" value=<%=agstrShiiresakiCD%>>
			<input type="hidden" name="hidShiireName" value=<%=agstrShiiresakiNm%>></td>
		<td width="50%" nowrap colspan=2>&nbsp;&nbsp;<a href="javascript:parent.main.asOpenSearchWin(<%=CON_SIIRE%>,1);" onMouseOver="window.status='仕入先・営業所を選択します';return true"><b><font color="#4169e1">営業所名：</font></b><font id="EigyoID" color="#4169e1"><%=agstrEigyoNm%></font></a>
			<input type="hidden" name="hidEigyoCD" value=<%=agstrEigyoCD%>>
			<input type="hidden" name="hidEigyoName" value=<%=agstrEigyoNm%>></td></form></tr>
<%
    'ADD Rev 9.4.6
	case CON_MAKERKBN
	'メーカー
%>
	<tr bgcolor="D5F1FF">
		<form name="frmMaker" method="post" target="_parent">
		<td width="100%" nowrap colspan=5>&nbsp;&nbsp;<a href="javascript:parent.main.asOpenSearchWin(<%=CON_MAKERKBN%>,0);" onMouseOver="window.status='メーカーを選択します';return true"><b><font color="#4169e1">メーカー名：</font></b><font id="MakerID" color="#4169e1"><%=agstrMakerNm%></font></a>
			<input type="hidden" name="hidMakerCD" value=<%=agstrMakerCD%>>
			<input type="hidden" name="hidMakerName" value=<%=agstrMakerNm%>></td>
		</form>
	</tr>
<%
	end select

End Sub
%>


<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/09/11 Ver 001 版数を001とする  by yamamura 
'************************************************************************
Dim apstrMsg	'ﾒｯｾｰｼﾞ

	select case apintMsgCd
	case 0
		apstrMsg = "表示できるメニューがありません(管理者に問い合わせてください)"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
</head>
<body bgcolor=Gainsboro >
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=apstrMsg%></strong></font></center></td></tr>
	</table>
</body>
	
</html>
<% 

End sub
%>





