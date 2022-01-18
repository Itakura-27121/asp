<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : 店舗メニューマスタの検索画面を作成
'*  備考        :
'*  更新履歴    : 2001/09/13 Ver 001 版数を001とする  by 山村
'*              : 2012/05/10 Rev 12.5.10 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化   
history.forward(); 

//検索範囲From＆Toのチェック
function ChkFromTo()
{	
	//txtFromチェック
	if (document.frmChgPage.txtFrom.value != ""){
		<% csChkMenuCd "document.frmChgPage.txtFrom","コード検索(From)" %>
	}
	//txtToチェック
	if (document.frmChgPage.txtTo.value != ""){
		<% csChkMenuCd "document.frmChgPage.txtTo","コード検索(To)" %>
	}
	
	//大小比較チェック
	<% csStrcompare "document.frmChgPage.txtFrom","document.frmChgPage.txtTo" %>
	if ((document.frmChgPage.hidYear.value==''&&document.frmChgPage.hidMonth.value==99&&document.frmChgPage.hidDay.value==99)==false){
		//現開始年を全角から半角へ変換
		<% csToHankaku "document.frmChgPage.hidYear" %>
		//現開始年数値チェック
		<% csIsCode "document.frmChgPage.hidYear" %>
		//現開始日チェック
		<%csChkDate "document.frmChgPage.hidYear","document.frmChgPage.hidMonth","document.frmChgPage.hidDay"%>
	}
	//分類選択
	if (document.frmChgPage.selBunruiList1.value == ""){
		alert("ﾒﾆｭｰ分類1を選択してください");
		document.frmChgPage.selBunruiList1.focus();
		return false;
	}
	if (document.frmChgPage.selBunruiList2.value == ""){
		alert("ﾒﾆｭｰ分類2を選択してください");
		document.frmChgPage.selBunruiList2.focus();
		return false;
	}
	return true;
}

//メニュー部門データ選択時に店舗CDをコマンド画面のフォーム(hidTenpoCd,hidMenuCd)に送る
function asDataSend(apintTenpoCd,apintMenuCd)
{
	//明細表示用
	frmMeisai.selTenpoCd.value = apintTenpoCd;
	frmMeisai.txtMenuCd.value = apintMenuCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}

//-->
</script>

<%
	call csSetCookie
	
	Dim aglngFrom				'検索範囲From
	Dim aglngTo					'検索範囲To
	Dim agstrKensakuNm			'検索条件名称
	Dim aglngBunrui1			'検索分類１ﾃﾞｰﾀ
	Dim aglngBunrui2			'検索分類２ﾃﾞｰﾀ
	Dim agstrTenpoData()		'検索結果データ
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
'	Dim agintHyoujiKensu		'表示件数
	Dim agintTenpoCd			'店舗CD
	Dim aglngKigyoCd			'企業CD
	Dim apGyotaiCd				'業態CD
	Dim agintIndex
	Dim agYear
	Dim agMonth
	Dim agDay
	Dim agYoyaku
	Dim NewName
	Dim agblnResultFlg			'検索結果フラグ

	'定数宣言
	Dim HYOUJI_KENSU 			'表示件数
	
	'メイン
	call asMain

	call csSetCookie
	
Sub asMain()
Dim xStrBunruiMenuCd1
Dim xStrBunruiMenuCd2

	'セッションチェック
	if not cfSessionChk then exit sub
	aglngKigyoCd = Session("wk_ComCD")
	
	'表示件数
	HYOUJI_KENSU = CINT(Request("selHyoujiKensuList"))
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then
		
		'SQL文
		xStr = " SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗区分 = 0"
		xStr = xStr & " ORDER BY 店舗CD"
		
		'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTenpoData,True)
		select case agintResultFlg
		case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
			call asDisplayMsg(1)
			exit sub
		case SQL_NG
		'DBエラー時処理
			call asDisplayMsg(9)
			exit sub
		case else
		'HTML文作成
			call asEditHTML_TenpoM
		end select

		'HTML文作成
%>	<tr>
		<td NOWRAP WIDTH="55px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">日付</font>
		</td>
		<td NOWRAP WIDTH="170px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type ="text" name="hidYear" style="WIDTH: 35px" maxlength="4" value="">年
			<select size="1" name="hidMonth" style="WIDTH: 40px">
				<option value="99" >&nbsp;</option>
<%
		for agintIndex = 1 to 12
			if cint(agintIndex) = cint(MONTH(NOW)) then
%>				<option value="<%=right("00" & agintIndex,2)%>" ><%=agintIndex %></option>
<%			else
%>				<option value="<%=right("00" & agintIndex,2)%>"><%=agintIndex %></option>
<%			end if
		next
%>			</select>月
			<select size ="1" name="hidDay" style="WIDTH: 40px">
				<option value="99">&nbsp;</option>
<%
		for agintIndex = 1 to 31
			if cint(agintIndex) = cint(DAY(NOW)) then
%>				<option value="<%=right("00" & agintIndex,2)%>" ><%=agintIndex %></option>
<%			else
%>				<option value="<%=right("00" & agintIndex,2)%>"><%=agintIndex %></option>
<%			end if
		next
%>			</select>日
		</td>
	</tr>
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font>
		</td>
		<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14" style="text-align:right">
			～
			<br>
			<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14" style="text-align:right">
		</td>
	</tr>
<%
		'SQL文
		xStr = " SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類 WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰ分類区分 = 1 " 
		xStr = xStr & " ORDER BY ﾒﾆｭｰ分類CD"
		'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTenpoData,True)
		select case agintResultFlg
			case SQL_NG
			'DBエラー時処理
				call asDisplayMsg(9)
				exit sub
		end select	
		'HTML文作成
			call asEditHTML_BunruiM1
		
		'SQL文
		xStr = " SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類 WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰ分類区分 = 2 " 
		xStr = xStr & " ORDER BY ﾒﾆｭｰ分類CD"
		'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTenpoData,True)
		select case agintResultFlg
			case SQL_NG
			'DBエラー時処理
				call asDisplayMsg(9)
				exit sub
		end select	
		'HTML文作成
			call asEditHTML_BunruiM2
%>			
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">名称</font></td>
		<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊
		</td>
	</tr>
	<tr>
		<td NOWRAP WIDTH="55px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新名称</font>
		</td>
		<td NOWRAP WIDTH="160px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		＊<input type="text" name="txtKanaNew" style="HEIGHT: 22px; WIDTH: 120px">＊
		</td>
	</tr>
	</table>
	<p>
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
	 onclick=" if (ChkFromTo()){asSetCookie(frmChgPage.selHyoujiKensuList.value);frmChgPage.submit();}" id="button1" name="btnSerch">
	<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear"></form>
	</center>	
	
	</body>
</html>
<%
		exit sub
		'初期検索画面表示のEND
	end if
	
	'Request変数取得
	'店舗CD
	if Request("selTenpoList")="NOSELECT" OR Request("selTenpoList")= "" then
		agintTenpoCd = ""
	else
		agintTenpoCd = Request("selTenpoList")
	end if
	' 日付
	agYear = Request("hidYear")
	agMonth = Request("hidMonth")
	agDay = Request("hidDay")
	agYoyaku = Request("hidYear") & "/" & Request("hidMonth") & "/" & Request("hidDay")
	if agYoyaku = "//" or agYoyaku = "/99/99" then
		agYoyaku = "0000/00/00"
	end if
	'ﾒﾆｭｰCDのFrom～To
	aglngFrom = Request("txtFrom")
	aglngTo = Request("txtTo")

	'ﾒﾆｭｰ分類
	if Request("selBunruiList1") <> "" then
		aglngBunrui1 = split(Request("selBunruiList1"),",")
		if aglngBunrui1(0) = "NOSELECT" Then
			aglngBunrui1 = ""
		else
			aglngBunrui1 = Request("selBunruiList1")
		end if
	end if
	
	if Request("selBunruiList2") <> "" then
		aglngBunrui2 = split(Request("selBunruiList2"),",")
		if aglngBunrui2(0) = "NOSELECT" Then
			aglngBunrui2 = ""
		else
			aglngBunrui2 = Request("selBunruiList2")
		end if
	end if

	'ﾒﾆｭｰ名称
	agstrKensakuNm = Request("txtKana")
	'新ﾒﾆｭｰ名称
	NewName = Request("txtKanaNew")

	'SQL文
	xStr = "SELECT M_店舗ﾒﾆｭｰ.店舗CD,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
	xStr = xStr & ",(CASE WHEN 新予約日 <= '" & agYoyaku & "' THEN M_店舗ﾒﾆｭｰ.新ﾒﾆｭｰ名称 ELSE M_店舗ﾒﾆｭｰ.ﾒﾆｭｰ名称 END)"
	xStr = xStr & ",店舗名称"
	xStr = xStr & " FROM M_店舗ﾒﾆｭｰ"
	xStr = xStr & " INNER JOIN M_店舗 ON M_店舗ﾒﾆｭｰ.企業CD = M_店舗.企業CD AND M_店舗ﾒﾆｭｰ.店舗CD = M_店舗.店舗CD"

	if aglngBunrui1 <> "" then
		'M_ﾒﾆｭｰ分類選択（分類1）の結合
		xStr = xStr & " LEFT JOIN (SELECT 企業CD,ﾒﾆｭｰ分類CD,KeyCD,メニューCD FROM M_ﾒﾆｭｰ分類選択"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 1"
		xStr = xStr & " AND M_ﾒﾆｭｰ分類選択.ﾒﾆｭｰ分類CD IN(" & aglngBunrui1 & ")) AS W_分類1店舗"
		xStr = xStr & " ON W_分類1店舗.企業CD = M_店舗ﾒﾆｭｰ.企業CD AND W_分類1店舗.KeyCD = M_店舗ﾒﾆｭｰ.店舗CD"
		xStr = xStr & " AND W_分類1店舗.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
		xStr = xStr & " LEFT JOIN (SELECT 企業CD,ﾒﾆｭｰ分類CD,KeyCD,メニューCD FROM M_ﾒﾆｭｰ分類選択"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰ分類区分 = 1 AND Key区分 = 2"
		xStr = xStr & " AND ﾒﾆｭｰ分類CD IN(" & aglngBunrui1 & ")) AS W_分類1共通"
		xStr = xStr & " ON W_分類1共通.企業CD = M_店舗ﾒﾆｭｰ.企業CD AND W_分類1共通.KeyCD = M_店舗.業態CD"
		xStr = xStr & " AND W_分類1共通.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
	end if

	if aglngBunrui2 <> "" then
		'M_ﾒﾆｭｰ分類選択（分類2）の結合
		xStr = xStr & " LEFT JOIN (SELECT 企業CD,ﾒﾆｭｰ分類CD,KeyCD,メニューCD FROM M_ﾒﾆｭｰ分類選択"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰ分類区分 = 2 AND Key区分 = 1"
		xStr = xStr & " AND ﾒﾆｭｰ分類CD IN(" & aglngBunrui2 & ")) AS W_分類2店舗"
		xStr = xStr & " ON W_分類2店舗.企業CD = M_店舗ﾒﾆｭｰ.企業CD AND W_分類2店舗.KeyCD = M_店舗ﾒﾆｭｰ.店舗CD"
		xStr = xStr & " AND W_分類2店舗.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
		
		xStr = xStr & " LEFT JOIN (SELECT 企業CD,ﾒﾆｭｰ分類CD,KeyCD,メニューCD FROM M_ﾒﾆｭｰ分類選択"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰ分類区分 = 2 AND (Key区分 = 2"
		xStr = xStr & " AND ﾒﾆｭｰ分類CD IN(" & aglngBunrui2 & "))"
		xStr = xStr & " AND (NOT Key区分 = 1 AND ﾒﾆｭｰ分類CD IN(" & aglngBunrui2 & "))) AS W_分類2共通"
		xStr = xStr & " ON W_分類2共通.企業CD = M_店舗ﾒﾆｭｰ.企業CD AND W_分類2共通.KeyCD = M_店舗.業態CD"
		xStr = xStr & " AND W_分類2共通.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
		

		xStr = xStr & " LEFT JOIN"
		xStr = xStr & " (SELECT 企業CD,KeyCD,Key区分,メニューCD"
		xStr = xStr & " FROM M_ﾒﾆｭｰ分類選択"
		xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd
		xStr = xStr & " AND ﾒﾆｭｰ分類区分 = 2"
		xStr = xStr & " AND Key区分 = 1"
		xStr = xStr & " group by 企業CD,KeyCD,Key区分,メニューCD) AS W_分類2店舗2"
		xStr = xStr & " ON W_分類2店舗2.企業CD = M_店舗ﾒﾆｭｰ.企業CD"
		xStr = xStr & " AND W_分類2店舗2.KeyCD = M_店舗ﾒﾆｭｰ.店舗CD"
		xStr = xStr & " AND W_分類2店舗2.ﾒﾆｭｰCD = M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
 
	end if
	
	xStr = xStr & " "
	xStr = xStr & "WHERE M_店舗ﾒﾆｭｰ.企業CD = " & aglngKigyoCd
	if agintTenpoCd <> "" then
		xStr = xStr & " AND M_店舗ﾒﾆｭｰ.店舗CD = " & agintTenpoCd
	end if
	if agYoyaku <> "0000/00/00" then
		xStr = xStr & " AND 予約日 <= '" & agYoyaku & "' AND 終了日 > '" & agYoyaku & "'"
	end if
	
	if aglngFrom <> "" then
		if aglngTo <> "" then
			xStr = xStr & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD >= '" & aglngFrom & "' AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD <= '" & aglngTo & "' "
		else
			xStr = xStr & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD >= '" & aglngFrom & "' "
		end if
	else
		if aglngTo <> "" then
			xStr = xStr & " AND M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD <= '" & aglngTo & "' "		
		end if
	end if
	
	if aglngBunrui1 <> "" then
		xStr = xStr & " AND (W_分類1店舗.ﾒﾆｭｰ分類CD IN(" & aglngBunrui1 & ")"
		xStr = xStr & "  OR (W_分類1共通.ﾒﾆｭｰ分類CD IN(" & aglngBunrui1 & ") AND W_分類1店舗.KeyCD IS NULL))"
	end if
	if aglngBunrui2 <> "" then
		xStr = xStr & " AND (W_分類2店舗.ﾒﾆｭｰ分類CD IN(" & aglngBunrui2 & ")"
		xStr = xStr & "  OR (W_分類2共通.ﾒﾆｭｰ分類CD IN(" & aglngBunrui2 & ") AND W_分類2店舗2.KeyCD IS NULL))"
	end if
	if agstrKensakuNm <> "" then
		xStr = xStr & " AND ﾒﾆｭｰ名称 LIKE '%" & agstrKensakuNm & "%'"
	end if
	if NewName <> "" then
		xStr = xStr & " AND 新ﾒﾆｭｰ名称 LIKE '%" & NewName & "%'"
	end if
	xStr = xStr & " ORDER BY M_店舗ﾒﾆｭｰ.店舗CD,M_店舗ﾒﾆｭｰ.ﾒﾆｭｰCD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")

	'検索データの取得
	Response.Write vbCRLF & "<!--" & xStr & "-->" & vbCRLF
	agintResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),CInt(HYOUJI_KENSU),aglngRcdNum,aglngTotalData,agstrTblData,True)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call  asDisplayMsg(10)
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call  asDisplayMsg(20)
	case SQL_NG
	'DBエラー時の処理
		call  asDisplayMsg(99)
	case else
	'HTML文作成
		call asEditHTML
	end select
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY>
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select	
	
	if agintResultFlg <> BUTTON_NONE then
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=1 CELLPADDING=1>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></TD></TR>
		</TABLE>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<FORM action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="hidden" name="selPage" value=<% = HYOUJI_KENSU %>>
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = HYOUJI_KENSU %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="selTenpoList" value="<% = agintTenpoCd %>">
		<input type="hidden" name="selBunruiList1" value="<% = aglngBunrui1 %>">				
		<input type="hidden" name="selBunruiList2" value="<% = aglngBunrui2 %>">
<!--	<input type="hidden" name="asEditHTML_BunruiM1" value=<% = HYOUJI_KENSU %>>
		<input type="hidden" name="asEditHTML_BunruiM2" value=<% = HYOUJI_KENSU %>>	 -->	
		<input type="hidden" name="txtKana" value=<% = agstrKensakuNm %>>
		<INPUT type="hidden" name="hidYear" value=<% = agYear %>>
		<input type="hidden" name="hidMonth" value=<% = agMonth %>>
		<input type="hidden" name="hidDay" value=<% = agDay %>>
		<input type="hidden" name="txtKanaNew" value=<% = NewName %>></FORM>
</BODY>
</HTML>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: asKekkaTbl 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*            : 2012/05/10 Rev 12.5.10 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'************************************************************************
Dim apintIndx 
Dim apintTenpoCd
Dim i

	%>
<!--	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">
		件（<% = aglngRcdNum/CInt(HYOUJI_KENSU)+1%> / <% = (aglngTotalData+CInt(HYOUJI_KENSU)-1)\CInt(HYOUJI_KENSU) %>ページ）
		</font></td></tr>
	</table>  -->
	
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr ALIGN="center">
		<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="15px">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">
		件（</font>
		<%if ccur(aglngTotalData) <= ccur(HYOUJI_KENSU) then%>
			<font color=white>1</font>
		<%else%>
		<SELECT name=selPage style="WIDTH: 45px" onchange="MovePage(this.value);frmChgPage.submit();">
		<%for i=1 to ccur((aglngTotalData+HYOUJI_KENSU-1)\HYOUJI_KENSU)
			if i = clng(aglngRcdNum)/clng(HYOUJI_KENSU)+1 then
				%><OPTION value="<%=i%>" selected><%=i%></OPTION><%
			else
				%><OPTION value="<%=i%>"><%=i%></OPTION><%
			end if
		next%></SELECT>
		<%end if%>
		<font color=white>/ <% = (aglngTotalData+HYOUJI_KENSU-1)\HYOUJI_KENSU %>ページ）</FONT>		
		</td></tr>
	</table>
	
	
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="27%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="73%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">メニュー名称</font></td></tr>
			<form action method="post" name="frmList">
	<%
	apintIndx = 0
	apintTenpoCd=99999
	Do until apintIndx > ubound(agstrTblData,2) 
		if clng(apintTenpoCd)<>clng(agstrTblData(0,apintIndx)) then
			apintTenpoCd=clng(agstrTblData(0,apintIndx))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2><%=agstrTblData(3,apintIndx)%></td></tr>
		<% else %>	
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--メニューCD-->
			<td align="right">
			<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,'<% = agstrTblData(1,apintIndx)%>');frmMeisai.submit();"><% = agstrTblData(1,apintIndx) %></a></td>
			<!--メニュー名称-->
			<td>
			<%if agstrTblData(2,apintIndx) <> "" then %>
				<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,'<% = agstrTblData(1,apintIndx)%>');frmMeisai.submit();"><% = agstrTblData(2,apintIndx) %></a></td>
			<%else%>
				&nbsp;
			<%end if%>
		</tr>
		<%
		 apintIndx = apintIndx + 1
		end if
	Loop
	%>
	</table>
	</form>
<!--明細表示-->
<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="selTenpoCd"> 
	<input type="hidden" name="txtMenuCd"></form>

	<%
end sub
%>

<%
Sub asEditHTML_TenpoM()
'************************************************************************
'*  関数名      : asEditHTML_TenpoM
'*  機能概要    : 店舗CD表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/01/10 Ver 001 版数を001とする  by 山村
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim apintIndx 
	'検索結果データ表示
	%>
<body onload="document.frmChgPage.selHyoujiKensuList.focus();">
	<center>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table WIDTH="248px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td ALIGN="center"><font color="white">メニュー検索</font></td>
	</tr>
	</table>

	<table WIDTH="248px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1"
	 bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>"
	 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>"
	 bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="HyoujiList" name="selHyoujiKensuList" style="WIDTH:45px">
<%
	for apintIndx=5 to 25 step 5
		if apintIndx=cint(HYOUJI_KENSU) then
%>				<option value="<%=apintIndx%>" selected><%=apintIndx%></option>
<%		else
%>				<option value="<%=apintIndx%>"><%=apintIndx%></option>
<%		end if
	next
%>			</select>
			<font color="black">件</font>
		</td>
	</tr>
	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗名称</font></td>
		<td NOWRAP align="center"  bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="5" id="TenpoList" name="selTenpoList" style="WIDTH:100%" ALIGN="center">
				<option value="NOSELECT" selected >選択なし </option>
<%
	apintIndx = 0
	Do until apintIndx > ubound(agstrTenpoData,2)  
%>				<option value="<% = agstrTenpoData(0,apintIndx) %>"><% = agstrTenpoData(1,apintIndx) %></option>
<%
		apintIndx = apintIndx + 1
	Loop
%>			</select>
		</td>
	</tr>
<%
end sub
%>

<%
Sub asEditHTML_BunruiM1()
'************************************************************************
'*  関数名　　: asEditHTML_BunruiM1
'*  版数　　　: 001
'*  機能概要　: メニュー分類１表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/04 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim apintIndx 
	'検索結果データ表示
	%>

	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">メニュー<BR>分類1</font></td>
		<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select Multiple size="5" id="BunruiList1" name="selBunruiList1" style="WIDTH:100%" ALIGN="center">
			<option value="NOSELECT" selected >選択なし </option>
			<%
			apintIndx = 0
			Do until apintIndx >= aglngTotalData
			%>
				<option value="<% = agstrTenpoData(0,apintIndx) %>"><% = agstrTenpoData(1,apintIndx) %></option>
			<%		
				 apintIndx = apintIndx + 1
			Loop
			%>
			</select></td></tr>
<%
end sub
%>

<%
Sub asEditHTML_BunruiM2()
'************************************************************************
'*  関数名　　: asEditHTML_BunruiM2
'*  版数　　　: 001
'*  機能概要　:  メニュー分類２表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/07/04 Ver 001 版数を001とする  by 田中
'************************************************************************
Dim apintIndx 
	'検索結果データ表示
	%>

	<tr>
		<td NOWRAP WIDTH="65px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">メニュー<BR>分類2</font></td>
		<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select Multiple size="5" id="BunruiList2" name="selBunruiList2" style="WIDTH:100%" ALIGN="center">
			<option value="NOSELECT" selected >選択なし </option>
			<%
			apintIndx = 0
			Do until apintIndx >= aglngTotalData
			%>
				<option value="<% = agstrTenpoData(0,apintIndx) %>"><% = agstrTenpoData(1,apintIndx) %></option>
			<%		 
				 apintIndx = apintIndx + 1
			Loop
			%>
			</select></td></tr>
<%
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "店舗マスタに該当データがありません"
	case 10
		apstrMsg = "検索データはありませんでした"
	case 20
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<body>
	<center>
	<strong><font color="red"><%=apstrMsg%></font></strong>
	<p>
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<input type="submit" value="検索画面に戻る" id="button1" name="subReturn">
		<input type="hidden" name="selHyoujiKensuList" value=<% = HYOUJI_KENSU %>></FORM></center>
</body>
</html>
<%
	
end sub
%>
<script Language="JavaScript">

function MovePage(xNum)
{

	ajDisable();

	frmChgPage.hidKensakuHoukou.value=1;
	frmChgPage.hidRcdNumber.value=<% = HYOUJI_KENSU%> * (xNum - 2);
	frmChgPage.submit();
}

function ajDisable(){
<%
	select case agblnResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
%>
	frmChgPage.btnBack.disabled=true;
<%
	case BUTTON_BOTH
	'途中のページのときの処理
%>
	frmChgPage.btnBack.disabled=true;
	frmChgPage.btnNext.disabled=true;
<%
	case BUTTON_NEXT
	'最初のページのときの処理
%>
	frmChgPage.btnNext.disabled=true;
<%
	end select
%>
	frmChgPage.selPage.disabled=true;
}
</script>