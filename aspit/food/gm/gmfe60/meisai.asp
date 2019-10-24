<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script language="JavaScript">
<!--
	history.forward();	//ブラウザの戻るボタンを無効化

//選択チェックボックスクリック時(従業員別)
function clkChkSentaku(xIdx){
	if (frmKoushin.elements['chkSentaku'+xIdx].checked == false){
		if (frmKoushin.rdoSyugyoumu[xIdx].checked == true){
			frmKoushin.rdoSyugyoumu[xIdx].checked = false
		}
	}
}
//主業務ラジオボタンチェック時(従業員別)
function clkrdoSyugyoumu_j(xIdx){
if (frmKoushin.elements['chkSyugyomu'+xIdx].checked == true){
		if (frmKoushin.elements['chkSentaku'+xIdx].checked == false){
			frmKoushin.elements['chkSentaku'+xIdx].checked = true
		}
	}
}
//選択チェックボックスクリック時(従業員別)
function clkChkSentaku_j(xIdx){
	if (frmKoushin.elements['chkSentaku'+xIdx].checked == false){
		if (frmKoushin.elements['chkSyugyomu'+xIdx].checked == true){
			frmKoushin.elements['chkSyugyomu'+xIdx].checked = false
		}
	}
}
//主業務チェックボックスチェック時(担当業務別)
function clkrdoSyugyoumu(xIdx){
	if (frmKoushin.rdoSyugyoumu[xIdx].checked == true){
		if (frmKoushin.elements['chkSentaku'+xIdx].checked == false){
			frmKoushin.elements['chkSentaku'+xIdx].checked = true
		}
	}
}
//選択チェックボックスクリック時(担当業務別)
function clkChkSentaku(xIdx){
	if (frmKoushin.elements['chkSentaku'+xIdx].checked == false){
		if (frmKoushin.rdoSyugyoumu[xIdx].checked == true){
			frmKoushin.rdoSyugyoumu[xIdx].checked = false
		}
	}
}
//前・次ページボタン押下時(担当業務別)
function afClkNextPage(xInt){
	frmKoushin.hidKensakuHoukou.value=xInt;
	if(frmKoushin.hidHensyuFlg.value=="1"){
		if (confirm("編集されています。更新しますか？")){
			//更新してページ移動
			frmKoushin.hidPhase.value="4";
			frmKoushin.submit();
		}else{
			//更新せずにページ移動
			frmKoushin.hidPhase.value="2";
			frmKoushin.submit();
		}
	}else{
		//更新せずにページ移動
		frmKoushin.hidPhase.value="2";
		frmKoushin.submit();
	}
}

//-->
</script>
</head>

<%
	Dim apstrResult				'検索結果
	Dim aplngKigyoCd			'企業CD
	Dim agstrPhase				'フェーズ
	Dim agstrSysDateTime		'システム日付
	Dim agintHyoujiKensu		'表示件数
	
	'従業員用別リスト表示用配列
	Dim agstrSyainTbl()
	Dim agintSyainCnt
	
	Const COL_GYOMUCD = 0
	Const COL_GYOMUNM = 1
	Const COL_SENTAKU = 2
	Const COL_SYUGYOMU = 3

	'担当業務別リスト表示用配列
	Dim agstrGyomuTbl()
	Dim aglngTotalData			'検索データ総数
	Dim aglngRcdNum				'先頭レコードナンバー	
	
	Const COL_SYAINCD = 0
	Const COL_SYAINKBN = 1
	Const COL_SYAINNM = 2
	Const COL_TENPOCD = 3
	Const COL_GYOMUCODE = 4
	Const COL_SYUGYOMUKBN = 5

	'メイン
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************

	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	agstrPhase = request("hidPhase")
	agintHyoujiKensu = request("selHyoujiKensu")
	agstrSysDateTime = cfSetDatetime
		
	'DB接続
	if not cfConnectDatabase() then 
		Call asDispHtml(SQL_NG)
		Exit sub
	End If
	objConn.BeginTrans
		
	select case agstrPhase 
	'①従業員別 リスト表示	
		case "0" 
  			'データ取得
			if not afGetSyainData() then 
				exit sub
			end if			
			'HTML作成
			call asSyainHtml		
			
	'①従業員別 更新処理
		case "1"
			'更新処理
			if not afUpdSyain() then 
				exit sub
			end if
			'更新終了HTML
			call asDispHtml(1)
	
	'②担当業務別 初期表示時 ＆ 前・次ボタン押下時(更新無）
		case "2"
			'データ取得
			if not asGetGyomuData() then 
				exit sub
			end if	
			'HTML作成
			call asGyoumuHtml
	
	'②担当業務別　更新処理ボタン押下時
		case "3"
			'データ更新(担当業務別)
			if not afUpdGyomu() then
				exit sub
			end if
			'更新終了HTML
			call asDispHtml(1)

	'②担当業務別　前・次ボタン押下時(更新有)
		case "4" 
			'データ更新(担当業務別)
			if not afUpdGyomu() then
				exit sub
			end if
			'データ取得
			if not asGetGyomuData() then 
				exit sub
			end if
			'HTML作成
			call asGyoumuHtml	

	end select

end sub
%>
<%
function afGetSyainData()
'************************************************************************
'*  関数名　　: function afGetSyainData() 
'*  版数　　　: 001
'*  機能概要　: 対象社員の担当業務設定を取得（従業員別）
'*  引数　　　: 無し
'*  戻り値　　: true;成功 false;失敗
'*  備考　　　:
'*  更新履歴　: 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
Dim xSql
	
	afGetSyainData = false

	xSql =   "select M_担当業務.業務CD"
	xSql = xSql & ", M_担当業務.業務名称"
	xSql = xSql & ", M_担当業務設定.業務CD"
	xSql = xSql & ", M_担当業務設定.主業務区分"
	xSql = xSql & " from M_担当業務"
	xSql = xSql & " left join M_担当業務設定"
	xSql = xSql & "   on  M_担当業務.企業CD = M_担当業務設定.企業CD"
	xSql = xSql & "   and M_担当業務.業務CD = M_担当業務設定.業務CD"
	xSql = xSql & "   and M_担当業務設定.従業員CD = " & request("hidSyainCd")
	xSql = xSql & " where M_担当業務.企業CD = " & request("hidKigyoCd") 

	select case cfMkArraySearchData(xSql,agintSyainCnt,agstrSyainTbl,false)
		case SQL_NG
		'ｴﾗｰ
			call csOutputLogTxt(err.number, "afGetSyainData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gare60")
			asDispHtml(SQL_NG)
			exit function
		case SQL_DATA_NONE
		'検索ﾃﾞｰﾀ無し
			asDispHtml(2)
			call cfCloseDatabase
			exit function
		case SQL_SUCCESS
	end select
	
	afGetSyainData = true

end function
%>
<%
Sub asSyainHtml()
'************************************************************************
'*  関数名　　: Sub asSyainHtml() 
'*  版数　　　: 001
'*  機能概要　: 明細HTML文作成（従業員別）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
Dim xIdx
%>
<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
<table ALIGN="center"><tr><td>
<table width="400px"  BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td width="70px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">従業員CD</font>
		</td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=request("hidSyainCd")%>
		</td>
	</tr>
	<tr height="22px">
		<td width="70px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">氏名</font>
		</td>
		<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%=request("hidSyainNm")%>
		</td>
	</tr>
</table>
<table width="400px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">担当業務</font>
		</td>
		<td width="50px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">選択</font>
		</td>
		<td width="50px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">主業務</font>
		</td>
	</tr>
	<% for xIdx= 0 to agintSyainCnt-1 %>
		<tr height="22px">
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<%= agstrSyainTbl(COL_GYOMUNM,xIdx) %>
			</td>
			<td align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% if isnull(agstrSyainTbl(COL_SENTAKU,xIdx)) then %>
					<input type="checkbox" name="chkSentaku<%=xIdx%>" value="<%=agstrSyainTbl(COL_GYOMUCD,xIdx)%>" onclick="clkChkSentaku(<%=xIdx%>);">
				<% else %>
					<input type="checkbox" name="chkSentaku<%=xIdx%>" value="<%=agstrSyainTbl(COL_GYOMUCD,xIdx)%>" onclick="clkChkSentaku(<%=xIdx%>)" checked>					
				<% end if %>	
				
			</td>
			<td align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% if agstrSyainTbl(COL_SYUGYOMU,xIdx)="1" then %>
					<input type="radio" name="rdoSyugyoumu" value="<%=xIdx%>" onclick="clkrdoSyugyoumu(<%=xIdx%>)"checked>
				<% else %>
					<input type="radio" name="rdoSyugyoumu" value="<%=xIdx%>" onclick="clkrdoSyugyoumu(<%=xIdx%>)" >					
				<% end if %>	
			</td>
		</tr>
	<% next %>	
	</table>
	<table width="400px" height="50px"align="center">
	<tr><td align="center">
		<input type="button" name=btnKoushin value="更新" style=" WIDTH: 90px"
		 onclick="frmKoushin.submit();">
	</td>
	<td align="center">
		<input type="button" name=btnReset value="入力リセット" onclick="reset();" style="WIDTH:90px">
	</td>
	</tr>
</tr></td></table>
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidSyainCd" value="<%=request("hidSyainCd")%>">
	<input type="hidden" name="hidKigyoCd" value="<%=request("hidKigyoCd")%>">
	<input type="hidden" name="hidSyainCnt" value="<%=agintSyainCnt%>">
</form>

<%
end sub
%>
<%
function afUpdSyain()
'************************************************************************
'*  関数名　　: function afUpdSyain() 
'*  版数　　　: 001
'*  機能概要　: 更新処理（従業員別）
'*  引数　　　: 無し
'*  戻り値　　: true;成功 false;失敗
'*  備考　　　:
'*  更新履歴　: 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xSentakuChk
Dim xIdx
Dim aplngRecCnt
DIm xRdoValue

on error resume next

	afUpdSyain = false

	xSql = "DELETE FROM M_担当業務設定 "
	xSql = xSql & " where 企業CD = " & request("hidKigyoCd")
	xSql = xSql & " and 従業員CD = " & request("hidSyainCd")
		
	objConn.execute xSql,aplngRecCnt
	if ERR.NUMBER = 0 then
		call csInsLog(0,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	else
		'ｴﾗｰﾛｸﾞ
		call csInsLog(0,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdSyain(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gare60")
		'データベース接続解除
		call cfCloseDatabase
		call asDispHtml(SQL_NG)
		exit Function
	end if
	
	xRdoValue = request("rdoSyugyoumu")
	if xRdoValue = "" then 
		xRdoValue = -1
	end if
	
	'表示件数分ループ
	for xIdx = 0 to request("hidSyainCnt") -1
	
		if request("chkSentaku" & xIdx) <> "" then
			xSql = "insert into M_担当業務設定 ("
			xSql = xSql & "企業CD, 従業員CD, 業務CD, 主業務区分, ﾕｰｻﾞID, 更新日付"
			xSql = xSql & ") VALUES ( "
			xSql = xSql & request("hidKigyoCd") & ", "
			xSql = xSql & request("hidSyainCd") & ", "
			xSql = xSql & request("chkSentaku" & xIdx) & ", "
			if xIdx = cint(xRdoValue) then 
				xSql = xSql & "1, "
			else 
				xSql = xSql & "0, "
			end if
			xSql = xSql & "'" & Session("LogonID") & "', "				
			xSql = xSql & "'" & agstrSysDateTime & " ')"

			objConn.execute xSql,aplngRecCnt
			if ERR.NUMBER = 0 then
				call csInsLog(0,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			else
				'ｴﾗｰﾛｸﾞ
				call csInsLog(0,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afUpdSyain(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gare60")
				'データベース接続解除
				call cfCloseDatabase
				call asDispHtml(SQL_NG)
				exit Function
			end if
		end if 

	next

	objConn.CommitTrans
	afUpdSyain = true

end function
%>
<%
function asGetGyomuData()
'************************************************************************
'*  関数名　　: function asGetGyomuData() 
'*  版数　　　: 001
'*  機能概要　: 対象の担当業務設定を取得（担当業務別）
'*  引数　　　: 無し
'*  戻り値　　: true;成功 false;失敗
'*  備考　　　:
'*  更新履歴　: 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xSyainFr
Dim xSyainTo

	asGetGyomuData = false
	
'社員CD設定
	if request("txtSyainCdFr") = "" then 
		xSyainFr = "0"
	else
		xSyainFr = request("txtSyainCdFr")
	end if
	if request("txtSyainCdTo") = "" then 
		xSyainTo = "99999999"
	else
		xSyainTo = request("txtSyainCdTo")
	end if
	
	xSql = "select wm_社員.社員CD"
	xSql = xSql & ", wm_社員.社員区分"
	xSql = xSql & ", wm_社員.氏名"
	xSql = xSql & ", wm_社員.店舗CD" 
	xSql = xSql & ", M_担当業務設定.業務CD"
	xSql = xSql & ", M_担当業務設定.主業務区分"
'FROM
	xSql = xSql & " from "
	xSql = xSql & "( select M_社員.企業CD"
	xSql = xSql & ", M_社員.社員CD"
	xSql = xSql & ", M_社員.社員区分"
	xSql = xSql & ", M_社員.氏名" 
	xSql = xSql & ", M_社員.退社年月日"
	xSql = xSql & ", M_社員.店舗CD"
	xSql = xSql & "  from M_社員"
	xSql = xSql & "  where M_社員.新店舗開始日 > '" & left(agstrSysDateTime,10) & "'" 
	xSql = xSql & " union " 
	xSql = xSql & "  select M_社員.企業CD"
	xSql = xSql & ", M_社員.社員CD"
	xSql = xSql & ", M_社員.社員区分"
	xSql = xSql & ", M_社員.氏名"
	xSql = xSql & ", M_社員.退社年月日"
	xSql = xSql & ", M_社員.新店舗CD"
	xSql = xSql & "  from M_社員"
	xSql = xSql & "  where M_社員.新店舗CD <> 0"
	xSql = xSql & ") as wm_社員 "
'JOIN
	xSql = xSql & " left join M_担当業務設定"
	xSql = xSql & "   on  wm_社員.企業CD = M_担当業務設定.企業CD"
	xSql = xSql & "   and wm_社員.社員CD = M_担当業務設定.従業員CD"
	xSql = xSql & "   and M_担当業務設定.業務CD = " & request("selGyoumu")
'WHERE
	xSql = xSql & " where wm_社員.企業CD = " & request("hidKigyoCd")
	'店舗
	xSql = xSql & " and wm_社員.店舗CD =" & request("selTenpo")
		
	xSql = xSql & "  and wm_社員.退社年月日 >= '" & left(agstrSysDateTime,10) & "'"
	'社員CD
	xSql = xSql & "  and wm_社員.社員CD between " & xSyainFr & " and " & xSyainTo 
	'社員氏名
	xSql = xSql & "   and wm_社員.氏名 like '%" & request("txtSyainNm") & "%'"
		
	'業務設定
	select case request("rdoSettei")
	case "0"
	case "1"
		xSql = xSql & " and M_担当業務設定.業務CD is not null "
	case "2"
		xSql = xSql & " and M_担当業務設定.業務CD is null "
	end select
'ORDER BY	
	xSql = xSql & " order by wm_社員.店舗CD, wm_社員.社員区分, wm_社員.社員CD"
	
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")	
	apstrResult = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrGyomuTbl,false)
		
	select case apstrResult
	case SQL_DATA_NONE
		'データ無し処理
		call asDispHtml(2)
		exit function
	case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
		'検索データ総数設定
		call asDispHtml(3)
		call cfCloseDatabase
		exit function
	case SQL_NG
		'エラー
		call asDispHtml(SQL_NG)
		call csOutputLogTxt(err.number, "asGetGyomuData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gare60")
		exit function
	end select	
	
	asGetGyomuData = true 
	
end function
%>
<%
sub asGyoumuHtml()
'************************************************************************
'*  関数名　　: sub asGyoumuHtml() 
'*  版数　　　: 001
'*  機能概要　: 明細HTML文作成（担当業務別）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
 Dim xIdx
 Dim xIdx_s
 Dim xNextBtn
 Dim xBackBtn
 Dim xAllSyainCd
 
 %>
<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" width="500px" align="center">
<tr align="center"><td NOWRAP align="center" valign="top">

<!--担当業務-->
<table ALIGN="center" height="100%" width="100%" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="22px">
		<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">担当業務</font>
		</td>
		<td bgcolor="<% = MASTER_TABLE_FIELD %>">
			<%= request("hidGyomuNm")%>
		</td>
	</tr>
</table>
<table height="20px" width="100%"><tr><td></td></tr></table>

<!--ヘッダー部-->
<%
	'ページ判定処理
	select case cint(apstrResult)
	case BUTTON_NONE
		'初回検索時,残りデータ無しの処理
		xNextBtn="disabled"
		xBackBtn="disabled"
	case BUTTON_BACK
		'最後のページのときの処理
		xNextBtn="disabled"
		xBackBtn=""
	case BUTTON_BOTH
		'途中のページのときの処理
		xNextBtn=""
		xBackBtn=""
	case BUTTON_NEXT
		'最初のページのときの処理
		xNextBtn=""
		xBackBtn="disabled"
	end select
%>
<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr>
		<td NOWRAP align="center" width="90px">
			<input type="button" value="前のデータ" name="btnBack" <%=xBackBtn%> style="WIDTH:90px"
			onclick="afClkNextPage(2);">
		</td>
		<td nowrap >
			<table WIDTH="100%" BORDER="1" CELLSPACING="0" CELLPADDING="0" bgcolor="<% = MASTER_TABLE_TITLE %>"><tr><td  ALIGN="center">
				<font color="white">件数：</font>
				<font color="white"><strong><% = aglngTotalData %></strong></font>
				<font color="white">
				件 (
				<select name="selPage" style="width:40px; text-align:right;" 
				 onchange="frmKoushin.hidRcdNumber.value=<%=agintHyoujiKensu%> * (this.value - 2);afClkNextPage(1);">
			<% for xIdx = 1 to (aglngTotalData + CInt(agintHyoujiKensu) - 1) \ CInt(agintHyoujiKensu) %>
				<% if CInt(aglngRcdNum / CInt(agintHyoujiKensu) + 1) = CInt(xIdx) then %>
					<option value="<%= xIdx %>" selected><%=xIdx%></option>
				<% else %>
					<option value="<%= xIdx %>"><%=xIdx%></option>
				<% end if %>
			<% next %>
				</select>
				 / <% = (aglngTotalData+CInt(agintHyoujiKensu)-1)\CInt(agintHyoujiKensu) %>ページ）
				</font>
			</td></tr></table>
		</td>
		<td NOWRAP align="center" width="90px">
			<input type="button" value="次のデータ" name="btnNext" <%=xNextBtn%> style="WIDTH:90px"
			onclick="afClkNextPage(1);">
		</td>
	</tr>
</table>

<table WIDTH="100%" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bgcolor="<% = MASTER_TABLE_TITLE %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="22px">
		<td width="70px">
			<font color="white">従業員CD</font>
		</td>
		<td width=50px">
			<font color="white">区分</font>
		</td>
		<td nowrap>
			<font color="white">氏名</font>
		</td>
		<td width="50px">
			<font color="white">選択</font>
		</td>
		<td width="50px">
			<font color="white">主業務</font>
		</td>
	</tr>

<!--明細-->
<% for xIdx = 0 to ubound(agstrGyomuTbl,2) %>
	<tr height="22px"  bgcolor="<% = MASTER_TABLE_FIELD %>" >
	<!--社員CD-->	
		<td align="right" >
			<%=agstrGyomuTbl(COL_SYAINCD,xIdx)%>
		</td>
	<!--社員区分-->
		<td align="center">
			<%select case Cint(agstrGyomuTbl(COL_SYAINKBN,xIdx))%>
			<%case 0%>
				社
			<%case 1%>
				Ｐ
			<%case 2%>
				Ａ
			<%end select%>
		</td>
	<!--氏名-->
		<td nowrap>
			<%=agstrGyomuTbl(COL_SYAINNM,xIdx)%>
		</td>	
	<!--選択チェックボックス-->
		<td align="center">
			<%if isnull(agstrGyomuTbl(COL_GYOMUCODE,xIdx))=false then %>
				<input type="checkbox" name="chkSentaku<%=xIdx%>" value=<%=agstrGyomuTbl(COL_SYAINCD,xIdx)%> checked
				 onclick="hidHensyuFlg.value='1';clkChkSentaku_j(<%=xIdx%>);">
			<%else%>
				<input type="checkbox" name="chkSentaku<%=xIdx%>" value=<%=agstrGyomuTbl(COL_SYAINCD,xIdx)%>
				 onclick="hidHensyuFlg.value='1';clkChkSentaku_j(<%=xIdx%>);">
			<%end if%>
		</td>
	<!--主業務チェックボックス-->
		<td align="center">
			<%if agstrGyomuTbl(COL_SYUGYOMUKBN,xIdx)="1" then %>
				<input type="checkbox" name="chkSyugyomu<%=xIdx%>" value=<%=agstrGyomuTbl(COL_SYAINCD,xIdx)%> checked
				 onclick="hidHensyuFlg.value='1';clkrdoSyugyoumu_j(<%=xIdx%>);">
			<%else%>
				<input type="checkbox" name="chkSyugyomu<%=xIdx%>" value=<%=agstrGyomuTbl(COL_SYAINCD,xIdx)%>
				 onclick="hidHensyuFlg.value='1';clkrdoSyugyoumu_j(<%=xIdx%>);">
			<%end if%>
		</td>
	</tr>
	  <%
	  '社員CDをカンマ編集値で格納
	  if xIdx = 0 then 
		xAllSyainCd = agstrGyomuTbl(COL_SYAINCD,xIdx)
	  else
	    xAllSyainCd = xAllSyainCd & "," & agstrGyomuTbl(COL_SYAINCD,xIdx)
	  end if
	  %>
<%next %>
</table>
<table height="50px" width="100%">
	<tr align="center">
		<td>
			<input type="button" name="btnKoushin" value="更新" style="width:90px;"
			 onclick="frmKoushin.submit();">
		</td>
		<td>
			<input type="button" name="btnReset" value="入力リセット" style="width:90px;" onclick="reset();">
		</td>
	</tr>
</table>
</td></tr></table>

	<input type="hidden" name="hidPhase" value="3">
	<input type="hidden" name="hidKigyoCd" value="<%=request("hidKigyoCd")%>">
	<input type="hidden" name="selTenpo" value="<%=request("selTenpo")%>">
	<input type="hidden" name="selGyoumu" value=<%=request("selGyoumu")%>>
	<input type="hidden" name="hidGyomuNm" value="<% = request("hidGyomuNm")%>">
	<input type="hidden" name="hidGyomuCnt" value="<%=ubound(agstrGyomuTbl,2)%>">
	<input type="hidden" name="hidAllSyainCd" value="<%=xAllSyainCd%>">
	<input type="hidden" name="hidKensakuHoukou">	
	<input type="hidden" name="selHyoujiKensu" value="<% = agintHyoujiKensu %>">
	<input type="hidden" name="hidRcdNumber" value="<% = aglngRcdNum %>">
	<input type="hidden" name="txtSyainCdFr" value="<% = Request("txtSyainCdFr") %>">
	<input type="hidden" name="txtSyainCdTo" value="<% = Request("txtSyainCdTo") %>">
	<input type="hidden" name="txtSyainNm" value="<% = Request("txtSyainNm") %>">
	<input type="hidden" name="rdoSettei" value="<% = Request("rdoSettei") %>">
	<input type="hidden" name="hidHensyuFlg" value="0">
</form>


<%
end sub
%>
<%
function afUpdGyomu()
'************************************************************************
'*  関数名　　: function afUpdGyomu() 
'*  版数　　　: 001
'*  機能概要　: 更新処理（担当業務別）
'*  引数　　　: 無し
'*  戻り値　　: true;成功 false;失敗
'*  備考　　　:
'*  更新履歴　: 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xSentakuChk
Dim xIdx
Dim aplngRecCnt

on error resume next

	afUpdGyomu = false
	
	'一旦対象データを削除
	xSql = "DELETE FROM M_担当業務設定 "
	xSql = xSql & " where 企業CD = " & request("hidKigyoCd") 
	xSql = xSql & " and 業務CD = " & request("selGyoumu")
	xSql = xSql & " and 従業員CD in ( " & request("hidAllSyainCd") & " )"
		
	objConn.execute xSql,aplngRecCnt
	if ERR.NUMBER = 0 then
		call csInsLog(0,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	else
		'ｴﾗｰﾛｸﾞ
		call csInsLog(0,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		objConn.RollbackTrans
		call csOutputLogTxt(err.number, "afUpdGyomu(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gare60")
		'データベース接続解除
		call cfCloseDatabase
		call asDispHtml(SQL_NG)
		exit Function
	end if
	
	'表示データ件数分ループ
	for xIdx = 0 to request("hidGyomuCnt") 
	
		'選択チェック有→データ追加
		if request("chkSentaku" & xIdx) <> "" then
			xSql = "insert into M_担当業務設定 ("
			xSql = xSql & "企業CD, 従業員CD, 業務CD, 主業務区分, ﾕｰｻﾞID, 更新日付"
			xSql = xSql & ") VALUES ( "
			xSql = xSql & request("hidKigyoCd") & ", "
			xSql = xSql & request("chkSentaku" & xIdx) & ", "
			xSql = xSql & request("selGyoumu") & ", "
			'主業務チェック
			if request("chkSyugyomu" & xIdx) <> "" then
				xSql = xSql	& "1, "		'有
			else 
				xSql = xSql & "0, "		'無
			end if
			xSql = xSql & "'" & Session("LogonID") & "', "				
			xSql = xSql & "'" & agstrSysDateTime & "')"

			objConn.execute xSql,aplngRecCnt
			if ERR.NUMBER = 0 then
				call csInsLog(0,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			else
				'ｴﾗｰﾛｸﾞ
				call csInsLog(0,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afUpdGyomu(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gare60")
				'データベース接続解除
				call cfCloseDatabase
				call asDispHtml(SQL_NG)
				exit Function
			end if
		end if 
	
		'主業務にチェック有→他の担当業務の主業務を0で更新
		if request("chkSyugyomu" & xIdx) <> "" then
			xSql = "update M_担当業務設定 "
			xSql = xSql & " set 主業務区分 = '0'"
			xSql = xSql & ", ﾕｰｻﾞID = '" &  Session("LogonID") & "'"
			xSql = xSql & ", 更新日付 = '" & agstrSysDateTime & "'"
			xSql = xSql & " WHERE 企業CD = " & request("hidKigyoCd")
			xSql = xSql & " and 従業員CD = " & request("chkSyugyomu" & xIdx)
			xSql = xSql & " and 業務CD <> " & request("selGyoumu")
			xSql = xSql & " and 主業務区分 = 1 "
		
			objConn.execute xSql,aplngRecCnt
			if ERR.NUMBER = 0 then
				call csInsLog(0,xSql,aplngRecCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			else
				'ｴﾗｰﾛｸﾞ
				call csInsLog(0,xSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.RollbackTrans
				call csOutputLogTxt(err.number, "afUpdGyomu(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gare60")
				'データベース接続解除
				call cfCloseDatabase
				call asDispHtml(SQL_NG)
				exit Function
			end if
		end if 
	
	next
	
	objConn.CommitTrans
	afUpdGyomu = true

end function
%>
<%
Sub asDispHtml(pPhase)
'************************************************************************
'*  関数名　　: asDispHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2007/09/07  Rev 7.9.7 新規作成  by 大庭
'************************************************************************
	Dim xMsg

	Select Case pPhase
		Case 1
			xMsg = "更新が終了しました"
		Case 2
			xMsg = "検索データがありませんでした"
		Case 3
			xMsg = "データが削除されています"
		Case Else
			xMsg = "データベースエラー(管理者に問い合わせてください)"
	End Select
%>
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
		<font color="red"><b><%=xMsg%></b></font>
		<input type="hidden" name="hidErr" value="<%=err.Description%>"></td></tr>
	</table>
</body>
</html>
<%	
End sub
%>

