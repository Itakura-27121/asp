<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2009/11/24 Rev 9.11.24 新規作成  by Seike
'*                : Rev 13.8.24  生産系の項目を抽出対象外とする(アイビー)  by 土井
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<!--#INCLUDE FILE="./apcommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<title>在庫実績ダウンロード</title>

<script Language="JavaScript">
<%	Call csFuncIsBlank %>
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
function ajSubmit()
{
	var jIdx;
	var jValue;
	
	//日付の大小チェック
	<% csDatecompare "parent.fraKensaku.frmKensaku.selFromYear","parent.fraKensaku.frmKensaku.selFromMonth","parent.fraKensaku.frmKensaku.selFromMonth","parent.fraKensaku.frmKensaku.selToYear","parent.fraKensaku.frmKensaku.selToMonth","parent.fraKensaku.frmKensaku.selToMonth" %>
	
	for (jIdx=0;jIdx<frmDL.chkKoumoku.length;jIdx++){
		if (frmDL.chkKoumoku[jIdx].checked==true){
			frmDL.btnDL[0].disabled=true;
			frmDL.btnDL[1].disabled=true;

			frmDL.hidDLTouroku.value = 1;
			// DLパターン登録の場合はDLパターン名が入力されているかチェック
			if(frmDL.txtDLPattern.value.length > 0) {
				if(! csFuncIsBlank(frmDL.txtDLPattern, "ダウンロードパターン名")) {
					// 空白文字しか入力されていなかった場合
					frmDL.btnDL[0].disabled=false;
					frmDL.btnDL[1].disabled=false;
					return;
				}

				if(confirm("ダウンロードパターンの登録を行いますか？(キャンセルを選択した場合はダウンロードのみが行われます)")) {
					frmDL.hidDLTouroku.value = 0;
				}
			}

			ajStartDL();
			return;
		}
	}
	alert("ダウンロードする項目を選択してください");
}

function ajStartDL()
{
	var jIdx2;
	
	// 年月
	frmDL.hidFromDate.value=parent.fraKensaku.frmKensaku.hidFromDate.value;
	frmDL.hidToDate.value=parent.fraKensaku.frmKensaku.hidToDate.value;
	// 企業
	<%
		if cint(Session("Wk_ComType"))=3 then
			If Request("selKigyo")<>"" Then
	%>	
		jValue="";
		for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selKigyo.length;jIdx2++){
			if (parent.fraKensaku.frmKensaku.selKigyo[jIdx2].selected==true){
				jValue=parent.fraKensaku.frmKensaku.selKigyo[jIdx2].value;
			}
		}
		frmDL.selKigyo.value=jValue;
	<%
			End If
	%>
	// 地区
	jValue="";
	for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selChiku.length;jIdx2++){
		if (parent.fraKensaku.frmKensaku.selChiku[jIdx2].selected==true){
			if (jValue!=""){jValue=jValue+","}
			jValue=jValue+parent.fraKensaku.frmKensaku.selChiku[jIdx2].value;
		}
	}
	frmDL.selChiku.value=jValue;
	// 業態
	jValue="";
	for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selGyotai.length;jIdx2++){
		if (parent.fraKensaku.frmKensaku.selGyotai[jIdx2].selected==true){
			if (jValue!=""){jValue=jValue+","}
			jValue=jValue+parent.fraKensaku.frmKensaku.selGyotai[jIdx2].value;
		}
	}
	frmDL.selGyotai.value=jValue;
	// 店舗
	jValue="";
	for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selTenpo.length;jIdx2++){
		if (parent.fraKensaku.frmKensaku.selTenpo[jIdx2].selected==true){
			if (jValue!=""){jValue=jValue+","}
			jValue=jValue+parent.fraKensaku.frmKensaku.selTenpo[jIdx2].value;
		}
	}
	frmDL.selTenpo.value=jValue;
<%
	end if
%>	// 部門
	jValue="";
	for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selBumon.length;jIdx2++){
		if (parent.fraKensaku.frmKensaku.selBumon[jIdx2].selected==true){
			if (jValue!=""){jValue=jValue+","}
			jValue=jValue+parent.fraKensaku.frmKensaku.selBumon[jIdx2].value;
		}
	}
	frmDL.selBumon.value=jValue;
	// 分類
	jValue="";
	for (jIdx2=0;jIdx2<parent.fraKensaku.frmKensaku.selDBunrui.length;jIdx2++){
		if (parent.fraKensaku.frmKensaku.selDBunrui[jIdx2].selected==true){
			if (jValue!=""){jValue=jValue+","}
			jValue=jValue+parent.fraKensaku.frmKensaku.selDBunrui[jIdx2].value;
		}
	}
	frmDL.selDBunrui.value=jValue;
	// 食材コード
	//SQL不正文字を削除する
	<% csChkSQL "parent.fraKensaku.frmKensaku.txtSyokuFrom" %>
	<% csChkSQL "parent.fraKensaku.frmKensaku.txtSyokuTo" %>
	frmDL.txtSyokuFrom.value=parent.fraKensaku.frmKensaku.txtSyokuFrom.value;
	frmDL.txtSyokuTo.value=parent.fraKensaku.frmKensaku.txtSyokuTo.value;

	// 食材名
	//SQL不正文字を削除する
	<% csChkSQL "parent.fraKensaku.frmKensaku.txtSyokuNm" %>
	frmDL.txtSyokuNm.value=parent.fraKensaku.frmKensaku.txtSyokuNm.value;
	ajOpenWin();
	frmDL.submit();
}
function ajAllChk(pFlg)
{
	var jIdx;
	for (jIdx=0;jIdx<frmDL.chkKoumoku.length;jIdx++){
		frmDL.chkKoumoku[jIdx].checked=pFlg;
	}
}

// サブウィンドウ
var subWin;
// サブウィンドウをポップアップで開く
function ajOpenWin()
{
	ajWindowClose();
	var url;
	var name;
	var style;
	
	url = '';
	
	name = 'StatusWin';
	
	var screenh=(parent.window.screen.height-100)/2;
	var screenw=(parent.window.screen.width-400)/2;
	
	style = 'width=400,height=100'
	style = style + ',left=' + screenw + ',top=' + screenh;
	style = style + ',toolbar=no,menubar=no,';
	style = style + ',scrollbar=no,status=no,location=no,resizable=no';
<%
	If afIsDebug() Then
		Response.Write vbTab & vbCRLF & vbTab & "style = 'width=900,height=650';"
		Response.Write vbCRLF & vbTab & "style = style + ',left=0,top=0';"
		Response.Write vbCRLF & vbTab & "style = style + ',toolbar=no,menubar=no,';"
		Response.Write vbCRLF & vbTab & "style = style + ',scrollbar=yes,status=yes,location=yes,resizable=yes';"
	End If
%>
	
	subWin = window.open(url, name, style);
}
// サブウィンドウを閉じる
function ajWindowClose()
{
	if (subWin!=null) {
		if (!subWin.closed) {
			subWin.close();
		}
		subWin = null;
	}
}

//-->
</script>
</head>

<%
'変数宣言
Dim aplngKigyoCd				'所属企業コード
Dim aplngTenpoCd				'所属店舗コード
Dim apstrDLPatternId			'DLﾊﾟﾀｰﾝID
Dim apstrDLPatternNm			'DLﾊﾟﾀｰﾝ名称
Dim apintComType				'ComType(ログイン情報 3:本部,4:店舗)
Dim apintPhase					'ﾌｪｰｽﾞ
Dim apstrKoumoku()				'DL項目
Dim apstrSession				'SESSIONID
Dim apstrWkTime					'作成日時
Dim apstrDLPattern()			'DLﾊﾟﾀｰﾝ
Dim aplngDLPatternCnt

	if cfSessionChk then 
		'データベース接続
		if cfConnectDatabase then
			call asMain()
			call cfCloseDatabase
		else
			call asErrorHTML(99)
		end if
	end if
	

Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'************************************************************************

	aplngKigyoCd=Session("WK_ComCD")
	apstrSession=Session.SessionID
	apstrDLPatternId = Left(Request("selDLPattern"), 3)
	If apstrDLPatternId = "" Or IsNull(apstrDLPatternId) Then
		apstrDLPatternId = 0
	End If
	apstrDLPatternNm = Mid(Request("selDLPattern"), 4)
	apintComType=Session("Wk_ComType")
	apintPhase=Request("hidPhase")

	'項目表示
	if Not(afGetData()) then
		exit sub
	end if
	' ダウンロードパターン取得
	If Not afGetDLPattern Then
		Exit Sub
	End If
	call asMakeHTML
	
end sub

function afGetData()
'************************************************************************
'*  関数名      : function afGetData()
'*  版数        : 001
'*  機能概要    : ダウンロード項目リスト取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'*              : Rev 13.8.24  生産系の項目を抽出対象外とする(アイビー)  by 土井
'************************************************************************
	Dim xSql
	Dim xTable
	Dim xWhere
	Dim xTemp

	afGetData=false

	xSql = "SELECT DL項目名,項目列番,集計区分 "
	xSql = xSql & " FROM (SELECT * FROM M_在庫実績DL管理 WHERE 利用区分=0 AND 企業CD=0"
	xSql = xSql & " UNION SELECT * FROM M_在庫実績DL管理 WHERE 利用区分=" & apintComType 
	xSql = xSql & " UNION SELECT * FROM M_在庫実績DL管理 WHERE 利用区分=0 AND 企業CD=" & aplngKigyoCd 
	xSql = xSql & " UNION SELECT * FROM M_在庫実績DL管理 WHERE 利用区分=" & apintComType & " AND 企業CD=" & aplngKigyoCd & ") TBL_DL"
	if Request("chkSoshikiK")<>"" then
		xWhere = xWhere & " OR SUM(条件_企業)>=1"
	end if	
	if Request("chkSoshikiC")<>"" then
		xWhere = xWhere & " OR SUM(条件_地区)>=1"
	end if	
	if Request("chkSoshikiG")<>"" then
		xWhere = xWhere & " OR SUM(条件_業態)>=1"
	end if	
	if Request("chkSoshikiT")<>"" then
		xWhere = xWhere & " OR SUM(条件_店舗)>=1"
	end if	
	if Request("chkSoshikiB")<>"" then
		xWhere = xWhere & " OR SUM(条件_部門)>=1"
	end if
	if Request("chkSyokuzaiD")<>"" then
		xWhere = xWhere & " OR SUM(条件_大分類)>=1"
	end if
	if Request("chkSyokuzaiC")<>"" then
		xWhere = xWhere & " OR SUM(条件_中分類)>=1"
	end if
	if Request("chkSyokuzaiS")<>"" then
		xWhere = xWhere & " OR SUM(条件_食材)>=1"
	end if
	if xWhere="" then
		xWhere = " OR SUM(条件_基本)>=1"
	end if
	'Rev 13.8.24 add
	xWhere = " AND DL項目名 NOT LIKE '%生産%'"
	
	xSql = xSql & " GROUP BY DL項目名,項目列番,集計区分,表示順位 HAVING " & MID(xWhere,5) & " ORDER BY 表示順位"

	select case cfMkArraySearchData(xSql,xTemp,apstrKoumoku,false)
	case SQL_NG
	'エラー
		Call csOutputLogtxt(Err.Number, "afGetData(meisai.asp) " & err.Description & "：" & xSql, "Error", "GGF350")
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	end select

	afGetData=true

end function
%>

<%
Function afGetDLPattern()
'************************************************************************
'*  関数名      : Function afGetDLPattern
'*  版数        : 001
'*  機能概要    : ダウンロードパターン情報を取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Rev9.11.24 新規作成 by Seike
'************************************************************************
	Dim xSql
	afGetDLPattern = False
	xSql = "select 項目列番 from M_在庫実績DLﾊﾟﾀｰﾝ管理 "
	xSql = xSql & " where 企業CD = " & aplngKigyoCd
	xSql = xSql & " and 更新ﾕｰｻﾞID = '" & Session("LogonID") & "' "
	xSql = xSql & " and ﾊﾟﾀｰﾝID = " & CLng(apstrDLPatternId)
	Select Case cfMkArraySearchData(xSql, aplngDLPatternCnt, apstrDLPattern, false)
		Case SQL_SUCCESS
			aplngDLPatternCnt = aplngDLPatternCnt - 1
		Case SQL_DATA_NONE
			Redim apstrDLPattern(1, 0)
			aplngDLPatternCnt = -1
		Case Else
			Call csOutputLogtxt(Err.Number, "afGetDLPattern(meisai.asp) " & Err.Description & "：" & xSql, "Error", "GGF350")
			call asErrorHTML(99)
			Exit Function
	End Select

	afGetDLPattern = True
	Exit Function
End Function
%>

<%
sub asMakeHTML
'************************************************************************
'*  関数名      : sub asMakeHTML()
'*  版数        : 001
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xIdx
Dim xBgColor
Dim xCtlNm
Dim xFlg
Dim xChecked
Dim xIdx2

	xFlg=false
%>
<body onunload="ajWindowClose();">
	<center>
	<form action="download.asp" method="POST" name="frmDL" onsubmit="return false" target="StatusWin">
	<input type="button" value="全選択" name="btnChecked_All" style="WIDTH: 75px" onclick="ajAllChk(true);">&nbsp;
	<input type="button" value="選択解除" name="btnChecked_None" style="WIDTH: 75px" onclick="ajAllChk(false);">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
	<input type="button" name="btnDL" value="ダウンロード" style="width:100px" onclick="ajSubmit();">
	<br>
	<br>
	<!--検索条件-->
	<table ALIGN="center" WIDTH="350px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td align="center" WIDTH="33%" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">ダウンロード項目</font></td>
		<td align="center" width="17%" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>要/不要</td>
		<td align="center" WIDTH="33%" bgcolor="<% = GG_TABLE_TITLE %>" nowrap>
			<font color="white">ダウンロード項目</font></td>
		<td align="center" width="17%" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>要/不要</td></tr>
<%	for xIdx=0 to ubound(apstrKoumoku,2) step 2	%>
	<tr height="22px">
<%		select case cint(apstrKoumoku(2,xIdx))
		case 1	
			xBgColor="MediumBlue"
			xCtlNm="hidSum"
		case else
			xBgColor=GG_TABLE_TITLE
			xCtlNm="hidNormal"
		end select
%>
		<td align="left" bgcolor="<% = xBgColor %>" nowrap>
			<font color="white"><%=apstrKoumoku(0,xIdx)%></font></td>
		<td align="center" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
<%		xChecked = "checked" %>
<%		For xIdx2 = 0 To aplngDLPatternCnt %>
<%			xChecked = "" %>
<%			If CStr(apstrKoumoku(1, xIdx)) = CStr(apstrDLPattern(0, xIdx2)) Then %>
				<!-- DLﾊﾟﾀｰﾝ管理テーブルに登録があるので選択状態にする -->
<%				xChecked = "checked"%>
<%				Exit For %>
<%			End If %>
<%		Next %>
			<input type="checkbox" value="<%=apstrKoumoku(1,xIdx)%>" name="chkKoumoku" <%=xChecked%>>
			<input type="hidden" name="<%=xCtlNm%>" value="<%=apstrKoumoku(1,xIdx)%>"></td>
<%		if xIdx+1<=ubound(apstrKoumoku,2) then	
			select case cint(apstrKoumoku(2,xIdx+1))
			case 1	
				xBgColor="MediumBlue"
				xCtlNm="hidSum"
			case else
				xBgColor=GG_TABLE_TITLE
				xCtlNm="hidNormal"
			end select
%>
		<td align="left" bgcolor="<% = xBgColor %>" nowrap>
			<font color="white"><%=apstrKoumoku(0,xIdx+1)%></font></td>
		<td align="center" bgcolor="<% = GG_TABLE_FIELD %>" nowrap>
<%		xChecked = "checked" %>
<%		For xIdx2 = 0 To aplngDLPatternCnt %>
<%			xChecked = "" %>
<%			If CStr(apstrKoumoku(1, xIdx+1)) = CStr(apstrDLPattern(0, xIdx2)) Then %>
				<!-- DLﾊﾟﾀｰﾝ管理テーブルに登録があるので選択状態にする -->
<%				xChecked = "checked"%>
<%				Exit For %>
<%			End If %>
<%		Next %>
			<input type="checkbox" value="<%=apstrKoumoku(1,xIdx+1)%>" name="chkKoumoku" <%=xChecked%>>
				<input type="hidden" name="<%=xCtlNm%>" value="<%=apstrKoumoku(1,xIdx+1)%>">
			</td></tr>
<%		else	%>
		<td align="left" bgcolor="<% = GG_TABLE_FIELD %>" nowrap colspan="2">&nbsp;</td></tr>
<%		end if	%>
<%	next	%>
	</table>
	<table ALIGN="center" WIDTH="350px">
	<tr height="20px">
		<td align="center" WIDTH="10%" bgcolor="MediumBlue" nowrap>&nbsp;</td>
		<td align="left" WIDTH="*" nowrap>集計項目</td>
	</tr>		
	</table>
	<table align="center" width="350px" border="0">
		<tr height="20px">
			<td align="right" width="140px">ダウンロードファイル名：</td>
			<td align="left" width="200px"><input type="text" name="txtDLName" value="在庫実績F" maxlength="30" style="width:150px"></td>
		</tr>
<%	If CStr(Session("ComType")) <> "1" Then %>
		<tr height="20px">
			<td align="right" width="140px">ダウンロードパターン名：</td>
			<td align="left" width="200px"><input type="text" name="txtDLPattern" value="<%=apstrDLPatternNm%>" maxlength="30" style="width:150px"></td>
		</tr>
<%	Else %>
		<input type="hidden" name="txtDLPattern" value>
<%	End If %>
	</table>
	<br>
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="rdoDatePtn" value="<%=request("rdoDatePtn")%>">
	<input type="hidden" name="hidFromDate" value="<%=request("hidFromDate")%>">
	<input type="hidden" name="hidToDate" value="<%=request("hidToDate")%>">
	<input type="hidden" name="rdoDenpyo" value="<%=request("rdoDenpyo")%>">
	<input type="hidden" name="selKigyo" value="<%=request("selKigyo")%>">
	<input type="hidden" name="selChiku" value="<%=request("selChiku")%>">
	<input type="hidden" name="selGyotai" value="<%=request("selGyotai")%>">
	<input type="hidden" name="selTenpo" value="<%=request("selTenpo")%>">
	<input type="hidden" name="selBumon" value="<%=request("selBumon")%>">
	<input type="hidden" name="selDBunrui" value="<%=request("selDBunrui")%>">
	<input type="hidden" name="txtSyokuFrom" value="<%=request("txtSyokuFrom")%>">
	<input type="hidden" name="txtSyokuTo" value="<%=request("txtSyokuTo")%>">
	<input type="hidden" name="txtSyokuNm" value="<%=request("txtSyokuNm")%>">
	<input type="button" value="全選択" name="btnChecked_All" style="WIDTH: 75px" onclick="ajAllChk(true);">&nbsp;
	<input type="button" value="選択解除" name="btnChecked_None" style="WIDTH: 75px" onclick="ajAllChk(false);">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
	<input type="button" name="btnDL" value="ダウンロード" style="width:100px" onclick="ajSubmit();">
	<input type="hidden" name="chkSoshikiK" value="<%= Request("chkSoshikiK") %>">
	<input type="hidden" name="chkSoshikiC" value="<%= Request("chkSoshikiC") %>">
	<input type="hidden" name="chkSoshikiG" value="<%= Request("chkSoshikiG") %>">
	<input type="hidden" name="chkSoshikiT" value="<%= Request("chkSoshikiT") %>">
	<input type="hidden" name="chkSoshikiB" value="<%= Request("chkSoshikiB") %>">
	<input type="hidden" name="chkSyokuzaiD" value="<%= Request("chkSyokuzaiD") %>">
	<input type="hidden" name="chkSyokuzaiC" value="<%= Request("chkSyokuzaiC") %>">
	<input type="hidden" name="chkSyokuzaiS" value="<%= Request("chkSyokuzaiS") %>">
	<input type="hidden" name="hidDLTouroku">
	</center>
	</form>
	
</body>
</html>
<%
end sub
%>

<%
Sub asErrorHTML(pErr)
'************************************************************************
'*  関数名      : Sub asErrorHTML(pErr)
'*  版数        : 001
'*  機能概要    : DBエラー時のHTML文作成
'*  引数        : pErr :エラーの種類
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2009/11/24 Ver 001 版数を001とする  by Seike
'************************************************************************
Dim xMsg  'エラーメッセージ
	
	'エラー分別
	select case cint(pErr)
	case 1
		xMsg = "DLできる項目がありませんでした"
	case 99
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = xMsg %><strong></font>
	</td></tr>
	</table>
	</center>

</body>
</html>
	
<%
end sub
%>
