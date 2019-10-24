<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<%
	Dim aglngKigyoCd		'企業CD
	Dim agintHyoujiKensu	'表示件数
	Dim apintResultFlg		'検索対象フラグ
	
	Dim agGyotaiCount		'業態マスタデータレコード数
	Dim agGyotaiTbl()		'業態マスタデータ格納テーブル
	Dim agTenpoCount		'店舗マスタデータレコード数
	Dim agTenpoTbl()		'店舗マスタデータ格納テーブル
	
	Dim apShoriMode			'処理モード
	Const MENU_MODE="menu"	'処理モード（ﾒﾆｭｰ指定)
	Const TENPO_MODE="tenpo"'処理モード（店舗指定)

	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ｸｯｷｰ取得
	call csGetCookie
	
	' DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(200)
		exit sub
	end if

	'ﾃﾞｰﾀ取得
	call asGetDate
	
	if apShoriMode = MENU_MODE then
		' メニュー指定
		call asMenuHtml()
	else
		' 店舗指定
		call asTenpoHtml()
	end if

	'JavaScript生成
	call asCreateJavaScript

	' DB接続解除
'	call cfCloseDatabase
end sub

'データ取得
sub asGetDate()

	'企業CD
	aglngKigyoCd = Session("WK_ComCD")

	'表示件数
	agintHyoujiKensu = Request("selHyoujiKensuList")
 	if IsNumeric(agintHyoujiKensu) = False or agintHyoujiKensu < 5 then
		agintHyoujiKensu = 5
	end if

	'処理モード
	apShoriMode = Request("ShoriMode")
	if apShoriMode <> MENU_MODE then
		apShoriMode = TENPO_MODE
	end if
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　メニュー指定時用の処理　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

sub asMenuHtml()
'************************************************************************
'*  関数名      : Sub asMenuHtml()
'*  版数        : 001
'*  機能概要    : メニュー指定時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/28 Ver 6.7.26 新規作成  by t.tanaka
'************************************************************************
Dim xIdx			'一時INDEX

	'コンボボックス作成
	if (asCreateComboSQL=false) then exit sub	
	
	' JavaScript生成
	call asEditMenuJavaScript()
%>
<body onload="afOnloadFunction();csChgSecondListValue(frmShiborikomi.selTenpoCd,0,0,false,true,selTenpoValue,selTenpoNm,selTenpoCnt);">
	<center>
	<form name="frmShiborikomi" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
	<table WIDTH="265px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="80px" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	</table>
	<table WIDTH="265px" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
			<td ALIGN="Center"><font color="white">絞込条件</font></td></tr></table>
	<!--ﾒﾆｭｰ指定-->
	<table WIDTH="265px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<colgroup WIDTH="80px" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
		<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
		<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
		<tr>
			<td NOWRAP>
				<font color="white">表示件数</font></td>
			<td NOWRAP width="100px">
				<select size="1" name="hidHyoujiKensu" style="WIDTH:45px">
				<%
					for xIdx=5 to 25 step 5
						if xIdx=cint(agintHyoujiKensu) then
				%>			<option value="<%=xIdx%>" selected><%=xIdx%></option>
						<%else%>
							<option value="<%=xIdx%>"><%=xIdx%></option>
				<%		end if
					next
				%>			</select>件</td>
			<td ALIGN="right">
				<input type="button" value="リセット" style="HEIGHT: 20px; WIDTH: 70px" name="resClear" onclick="afResetFunction()"></td></tr>
	<tr>
		<td NOWRAP>
			<font color="white" id="idLabelTenpoGyotai">業態名称</font></td>
		<td NOWRAP colspan="2" ALIGN="center">
			<select size="1" name="selGyotaiCD" style="WIDTH:100%" ALIGN="center" onchange="csChgSecondListValue(frmShiborikomi.selTenpoCd,this.selectedIndex,0,false,true,selTenpoValue,selTenpoNm,selTenpoCnt);">
				<%
					call csMakeList(agGyotaiTbl, 0, 1, 0, false, agGyotaiCount)
				%>
			</select></td></tr>
	<tr>
		<td width="18%" NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗名称</font></td>
		<td  colspan="2" width="67%" NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<select size="4" name="selTenpoCd" style="WIDTH:100%" ALIGN="center">
		</select></td></tr>
	<tr>
		<td NOWRAP>
			<font color="white">店舗コード</font></td>
		<td NOWRAP colspan="2">
			<input type="text" name="txtCodeFrom" maxlength="4" style="HEIGHT: 22px; WIDTH: 75px; text-ALIGN:right">
			～
			<input type="text" name="txtCodeTo" maxlength="4" style="HEIGHT: 22px; WIDTH: 75px; text-ALIGN:right"></td></tr>
	<tr>
		<td NOWRAP>
			<font color="white">店舗名称</font></td>
		<td NOWRAP colspan="2">
			＊<input type="text" name="txtTenpoNm" style="HEIGHT: 22px; WIDTH: 145px">＊
		</td></tr>
	<tr>
		<td NOWRAP>
			<font color="white">選択状態</font></td>
		<td NOWRAP colspan="2">
			<input type="radio" name="rdoSentaku" value="0" checked>全件
			<input type="radio" name="rdoSentaku" value="1">選択分
			<input type="radio" name="rdoSentaku" value="2">未選択
		</td></tr></table>
	<input type="hidden" name="ShoriMode" value=<%=TENPO_MODE%>>
	</form>
<%
	call asWriteFrmListHtml
%>	</center>
</body>
</html>
<%
end sub

function asCreateComboSQL()
'************************************************************************
'*  関数名      : asCreateComboSQL
'*  版数        : 001
'*  機能概要    : コンボ作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/01/19 Ver 001 版数を001とする  by t.tanaka
'************************************************************************
	
	asCreateComboSQL= false

		' 業態データを取得
		xStr = " SELECT 業態CD,業態名称 FROM M_業態"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
		xStr = xStr & " UNION SELECT 0 AS 業態CD, '選択なし' AS 業態名称 FROM M_業態 "
		xStr = xStr & " ORDER BY M_業態.業態CD"

		'検索データの取得
		apintResultFlg = cfMkArraySearchData(xStr,agGyotaiCount,agGyotaiTbl,false)
		select case apintResultFlg
			case SQL_NG
			'DBエラー時処理
				call asDisplayMsg(9)
				exit function
			case else

			' 店舗データを取得
			xStr = " SELECT 業態CD,店舗CD,店舗名称 FROM M_店舗"
			xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
			xStr = xStr & " UNION SELECT 0 AS 業態CD, 店舗CD, 店舗名称 FROM M_店舗 "
			xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
			xStr = xStr & " ORDER BY 業態CD,店舗CD"

			'検索データの取得
			apintResultFlg = cfMkArraySearchData(xStr,agTenpoCount,agTenpoTbl,false)
			select case apintResultFlg
				case SQL_NG
				'DBエラー時処理
					call asDisplayMsg(9)
					exit function
			end select

			' Java配列作成（業態）
			' メニューグループ用Java配列作成		
			cgstrSecondValueNm	= "selTenpoValue"							'店舗VALUE JAVA格納配列名
			cgstrSecondTextNm = "selTenpoNm"								'店舗TEXT JAVA格納配列名
			cgstrSecondCountNm	= "selTenpoCnt"								'店舗毎カウント JAVA格納配列名
			call csMoveArray(agGyotaiTbl,cgintFirst)						'業態セット
			call csMoveArray(agTenpoTbl,cgintSecond)						'店舗セット
			call csMakeSecondArray(apintResultFlg,agGyotaiCount,0,0,1,2)	'Java配列セット
			call csChgSecondListValue()
		end select
		
	asCreateComboSQL=true
	
End function

sub asEditMenuJavaScript()
'************************************************************************
'*  関数名      : Sub asEditMenuJavaScript()
'*  版数        : 001
'*  機能概要    : メニューリスト表示HTMLのJavaScript部分作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by t.tanaka
'************************************************************************
%>
<script Language="JavaScript">
<!--
// 入力リセットの処理
function afResetFunction()
{
	frmShiborikomi.reset();
	var apintShiborikomiKensu = csGetCookie("Default<% =apShoriMode %>ShiborikomiKensu");
	if (apintShiborikomiKensu=="") {
		apintShiborikomiKensu=5;
	}
	frmShiborikomi.hidHyoujiKensu.value=apintShiborikomiKensu
	csChgSecondListValue(frmShiborikomi.selTenpoCd,0,0,false,true,selTenpoValue,selTenpoNm,selTenpoCnt);
}
-->
</script>
<%
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　店舗指定時用の処理　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

sub asTenpoHtml()
'************************************************************************
'*  関数名      : Sub asTenpoHtml()
'*  版数        : 001
'*  機能概要    : 店舗指定時のHTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/29 Ver 6.7.26 新規作成  by t.tanaka
'*          　　: Rev 12.5.25 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim xIdx
%>
<script Language="JavaScript">
<!--
// 入力リセットの処理
function afResetFunction()
{
	frmShiborikomi.reset();
	var apintShiborikomiKensu = csGetCookie("Default<% =apShoriMode %>ShiborikomiKensu");
	if (apintShiborikomiKensu=="") {
		apintShiborikomiKensu=5;
	}
	frmShiborikomi.hidHyoujiKensu.value=apintShiborikomiKensu
}
-->
</script>
<!--店舗指定-->
<body onload="afOnloadFunction();">
	<center>
	<form name="frmShiborikomi" method="post" action="meisai.asp" target="fraMeisai" onsubmit="return false">
	<table WIDTH="265px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="80px" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	
	<table WIDTH="265px" HEIGHT="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr BGCOLOR="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">絞込条件</font></td></tr></table>
	
	<table WIDTH="265px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" BORDERCOLOR="<% = MASTER_TABLE_BORDERCOLOR %>" BORDERCOLORDARK="<% = MASTER_TABLE_BORDERCOLORDARK %>" BORDERCOLORLIGHT="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<colgroup WIDTH="80px" BGCOLOR="<% = MASTER_TABLE_TITLE %>" style="color:white"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<colgroup BGCOLOR="<% = MASTER_TABLE_FIELD %>"></colgroup>
	<tr>
		<td NOWRAP>
			<font color="white">表示件数</font></td>
		<td NOWRAP width="100px">
			<select size="1" name="hidHyoujiKensu" style="WIDTH:45px">

<%	for xIdx=5 to 25 step 5
		if xIdx=cint(agintHyoujiKensu) then
%>				<option value="<%=xIdx%>" selected><%=xIdx%></option>
		<%else%>
				<option value="<%=xIdx%>"><%=xIdx%></option>

<%		end if
	next
%>			</select>件
		</td>
		<td ALIGN="right">
			<input type="button" value="リセット" style="HEIGHT: 20px; WIDTH: 70px" name="resClear" onclick="afResetFunction()">
		</td>
	</tr>
	<tr>
		<td NOWRAP>
			<font color="white">日付</font>
		</td>
		<td NOWRAP colspan="2">
			<input type="text" name="txtYear" style="HEIGHT: 22px; WIDTH: 35px" maxlength="4" value>年
			<select size="1" name="selMonth" style="WIDTH: 40px">
				<option value="00" selected>&nbsp;</option>
<%
	for xIdx=1 to 12
%>				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
<%
	next
%>			</select>月
			<select size="1" name="selDay" style="WIDTH: 40px">
				<option value="00" selected>&nbsp;</option>
<%
	for xIdx=1 to 31
%>				<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option>
<%
	next
%>			</select>日</td></tr>	
	<tr>
		<td NOWRAP>
			<font color="white">コード</font></td>
		<td NOWRAP colspan="2">
			<input type="text" name="txtCodeFrom" maxlength="14" style="HEIGHT: 22px; WIDTH: 110px; text-ALIGN:right">
			～<br>
			<input type="text" name="txtCodeTo" maxlength="14" style="HEIGHT: 22px; WIDTH: 110px; text-ALIGN:right"></td></tr>
	<tr>
		<td NOWRAP>
			<font color="white">名称</font></td>
		<td NOWRAP colspan="2">
			＊<input type="text" name="txtName" style="HEIGHT: 22px; WIDTH: 145px">＊</td></tr>
	<tr>
		<td NOWRAP>
			<font color="white">新名称</font></td>
		<td NOWRAP colspan="2">
			＊<input type="text" name="txtNewName" style="HEIGHT: 22px; WIDTH: 145px">＊</td></tr></table>
	<input type="hidden" name="ShoriMode" value=<%=MENU_MODE%>></form>
<%
	call asWriteFrmListHtml
%>	</center>
</body></html>

<%
end sub

'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　共通　　　　　　　　　　　　　　　　■
'■　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　　■
'■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■

sub asWriteFrmListHtml()
'************************************************************************
'*  関数名      : Sub asWriteFrmListHtml()
'*  版数        : 001
'*  機能概要    : fraList表示切替の処理フォーム表示HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by t.tanaka
'************************************************************************
%>	<!--fraList表示切替の処理（初期ロード時用）-->
	<form action="list.asp" method="POST" name="frmList" target="fraList" onsubmit="return false">
		<input type="hidden" name="ShoriMode">
		<input type="hidden" name="KensakuPhase">
		<input type="hidden" name="selHyoujiKensuList">
	</form>
<%
end sub

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by t.tanaka
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 100, 210, 220
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	case 101, 211, 221
		apstrMsg = "検索結果がありませんでした。"
	case 102, 212, 222
		apstrMsg = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
	case 200
		apstrMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
	case 230, 240
		apstrMsg = "データ更新エラー<br>(管理者に問い合わせてください)"
	case else
		if (apintMsgCd >= 1000 and apintMsgCd < 2000) then
			apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
		elseif  (apintMsgCd >= 2000 and apintMsgCd < 3000) then
			apstrMsg = "検索結果がありませんでした。"
		elseif  (apintMsgCd >= 3000 and apintMsgCd < 4000) then
			apstrMsg = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		else
			apstrMsg = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		end if
	end select

%>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" <tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>--></td></tr></table></body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End sub

'JavaScriptの生成
sub asCreateJavaScript()
%>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

// 初期ロード時の処理
function afOnloadFunction()
{
	var apintListKensu = csGetCookie("Default<% =apShoriMode %>ListKensu");
	if (apintListKensu=="") {
		apintListKensu=5;
	}
	frmList.KensakuPhase.value='0';
	frmList.selHyoujiKensuList.value=apintListKensu;
	frmList.ShoriMode.value='<% =apShoriMode %>';
	frmList.submit();
}
-->
</script>
<%
end sub
%>