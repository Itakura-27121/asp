<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_core.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メニューマスタのデータ更新を確認
'*  備考　　　    :
'*  更新履歴      : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'*                : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<SCRIPT Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
/*********検索実行後のコマンド画面の変更処理(検索データ無し)*************/
function CommandRedrawNone()
{
	frmCommand.hidCommandPhase.value=0;
	frmCommand.selHyoujiKensuList.value=parent.fraList.frmChgPage.selHyoujiKensuList.value;
	frmCommand.submit();
}
-->
</SCRIPT>

<%
	Dim agstrButtonNm		'フォームボタン名(value)
	Dim aglngKigyoCd		'企業CD
	Dim agintColspan
	Dim agaryBaika           '売価
	Dim agaryGenka           '原価
	Dim agaryGenkaritsu      '原価率
	Dim agaryNewBaika        '新売価
	Dim agaryNewGenka        '新原価
	Dim agaryNewGenkaritsu   '原価率
	Dim agaryColumnI         '項目名1
	Dim agaryColumnII        '項目名2
	Dim agstrMenu()          '未使用ﾒﾆｭｰ配列
	Dim agintMenuCnt         '未使用ﾒﾆｭｰ配列数
	
	'メイン
	call Main
	'DB接続解除
	call cfCloseDatabase
	
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML
		exit sub
	end if
	
	aglngKigyoCd = Session("wk_ComCD")
		
	'インラインフレームデータ取得
	Call asGetIfameData
	
	'未使用店舗追加更新がない場合
	if Request("hidMishiyoCount") = "" then
		'【未使用店舗取得】
		xStr = " SELECT M_店舗.店舗名称 FROM M_店舗未使用ﾒﾆｭｰ"
		xStr = xStr & " LEFT JOIN M_店舗"
		xStr = xStr & " ON M_店舗未使用ﾒﾆｭｰ.企業CD=M_店舗.企業CD"
		xStr = xStr & " AND M_店舗未使用ﾒﾆｭｰ.店舗CD=M_店舗.店舗CD"
		xStr = xStr & " WHERE M_店舗.企業CD = " & aglngKigyoCd
		xStr = xStr & " AND M_店舗.業態CD = " & Request("hidGyotaiCd")
		xStr = xStr & " AND M_店舗未使用ﾒﾆｭｰ.ﾒﾆｭｰCD = " & Request("txtMenuCd")
		xStr = xStr & " ORDER BY M_店舗未使用ﾒﾆｭｰ.店舗CD"

		select case cfMkArraySearchData(xStr,agintMenuCnt,agstrMenu,false)
		case SQL_NG
		'DBエラー時処理
			call csOutputLogTxt(err.number, "asMain(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
			call asErrorHTML
			exit sub
		end select
	end if
	
	Select case Request("hidPhase")
	case 7
	'削除
		%>
		<body onload="CommandRedrawNone();">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
					<p><center><font color="red"><b>以下の内容を削除しますか？</b></font></center>
					<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "削除"
	case 8
	'新規登録
		'データチェック
		if not afTourokuChk then exit sub
		%>
		<body onload="CommandRedrawNone();">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red"><b>以下の内容を登録しますか？</b></font></center>
				<input type="hidden" name="hidPhase" value="3">
		<%
		agstrButtonNm = "登録"
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
		<body onload="CommandRedrawNone();">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center"><td NOWRAP align="center">
				<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai">
				<p><center><font color="red"><b>以下の内容で更新しますか？</b></font></center>
				<input type="hidden" name="hidPhase" value="1">
		<%
		agstrButtonNm = "更新"
	End select

	call asEditHTML

End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 確認画面のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/10/04 Ver 7.10.1 新規作成  by Iiduka
'*            : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xData
Dim xColumn
Dim xaryMishiyo

'消費税率区分表示値設定用
Dim xListTaxSelectBox(1, 1)
xListTaxSelectBox(0, 0) = "0"
xListTaxSelectBox(1, 0) = "軽減"
xListTaxSelectBox(0, 1) = "1"
xListTaxSelectBox(1, 1) = "標準"

'HTML作成
%>
	<table align="center" border="1" cellpadding="1" cellSpacing="1" width="720px" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
<% if Request("hidPhase") = 8 then %>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=agintColspan%>">
			&nbsp;<label><% = Request("hidGyotaiNm") %></label></td></tr>
<% end if %>		
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰCD</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=agintColspan%>">&nbsp;<label><% = Request("txtMenuCd") %></label>
				<input type="hidden" name="hidMenuCd" value="<% = Request("txtMenuCd") %>"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ名称</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=agintColspan%>">&nbsp;<label><% = Request("txtMenuNm") %></label>
				<input type="hidden" name="hidMenuNm" value="<% = Request("txtMenuNm") %>"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ｶﾅ名称</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=agintColspan%>">&nbsp;<label><% = Request("txtMenuKana") %></label>
				<input type="hidden" name="hidMenuKana" value="<% = Request("txtMenuKana") %>"></td></tr>
		<tr HEIGHT="26px">
			<td width="114px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">開始日</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=agintColspan%>">
				<%if request("txtStartYear") & "/" & request("selStartMonth") & "/" & request("selStartDay") = "/99/99" then%>
				&nbsp
				<%else%>
					&nbsp;<label><%=request("txtStartYear") & "/" & request("selStartMonth") & "/" & request("selStartDay")%></label>
				<%end if%>
				<input type ="hidden" name="hidStartYear" value="<%=request("txtStartYear")%>">
				<input type ="hidden" name="hidStartMonth" value="<%=request("selStartMonth")%>">
                <input type ="hidden" name="hidStartDay" value="<%=request("selStartDay")%>">
              </td></tr>
		<tr HEIGHT="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了日</font></td>
			<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=agintColspan%>">
				<%if request("txtEndYear") & "/" & request("selEndMonth") & "/" & request("selEndDay") = "/99/99" then%>
				&nbsp
				<%else%>
					&nbsp;<label><%=request("txtEndYear") & "/" & request("selEndMonth") & "/" & request("selEndDay")%></label>
				<%end if%>
				<input type ="hidden" name="hidEndYear" value="<%=request("txtEndYear")%>">
				<input type ="hidden" name="hidEndMonth" value="<%=request("selEndMonth")%>">
                <input type ="hidden" name="hidEndDay" value="<%=request("selEndDay")%>">
              </td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">商品情報</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=agintColspan%>">&nbsp;<label><% = Request("txtItemData") %></label>
				<input type="hidden" name="hidItemData" value="<% = Request("txtItemData") %>"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ボタンカラー</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=agintColspan%>">
				<table><tr><td height="20px" width="50px" bgcolor="<% = Request("radButtonColor") %>"></td></tr></table>
				<input type="hidden" name="hidButtonColor" value="<% = Request("radButtonColor") %>"></td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=agintColspan%>">&nbsp;<label><% = Request("hidBumonNm") %></label>
				<input type="hidden" name="hidBumonCd" value="<% = Request("selBumonList") %>"></td></tr>

		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">消費税率区分</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%cwStr(agintColspan)%>">&nbsp;<label><%cwStr(xListTaxSelectBox(1, Request("selTaxKubun"))) %></label>
				<input type="hidden" name="hidTaxKubun" value="<%cwStr(Request("selTaxKubun")) %>"></td></tr>
        <%if request("selNewTaxStartDate_Y") <> "" then%>
		    <tr HEIGHT="26px">
			    <td width="120px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新消費税率開始日</font></td>
			    <td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%cwStr(agintColspan)%>">
                    &nbsp;<label><%cwStr(request("selNewTaxStartDate_Y") & "/" & request("selNewTaxStartDate_M") & "/" & request("selNewTaxStartDate_D"))%></label>
				    <input type ="hidden" name="hidNewTaxStartDateYear" value="<%cwStr(request("selNewTaxStartDate_Y"))%>">
				    <input type ="hidden" name="hidNewTaxStartDateMonth" value="<%cwStr(request("selNewTaxStartDate_M"))%>">
                    <input type ="hidden" name="hidNewTaxStartDateDay" value="<%cwStr(request("selNewTaxStartDate_D"))%>">
                  </td></tr>
		    <tr height="26px">
			    <td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新消費税率区分</font></td>
			    <td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%cwStr(agintColspan)%>">&nbsp;<label><%cwStr(xListTaxSelectBox(1, Request("selNewTaxKubun"))) %></label>
				    <input type="hidden" name="hidNewTaxKubun" value="<%cwStr(Request("selNewTaxKubun")) %>"></td></tr>
		<%else%>
			<input type ="hidden" name="hidNewTaxStartDateYear" value="9999">
			<input type ="hidden" name="hidNewTaxStartDateMonth" value="99">
            <input type ="hidden" name="hidNewTaxStartDateDay" value="99">
            <input type ="hidden" name="hidNewTaxKubun" value="0">
		<%end if%>



        <% if CInt(Request("hidCount2")) <> 0 then %>
			<tr HEIGHT="26px">
				<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
					<font color="white"><%=Request("hidKoumokuNm2")%></font></td>
				<% for xIdx = 0 to (CInt(Request("hidCount2"))-1) %>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" colspan="<%=Request("hidCount1")%>">
						<font color="white"><%=agaryColumnII(xIdx)%></font></td>
				<% next %>
			</tr>
		<% end if%>
		<% if CInt(Request("hidCount1")) <> 0 then  
			  if CInt(Request("hidCount2")) = 0 then
			    xData = 0
			  else
				xData = CInt(Request("hidCount2")) - 1
			  end if
		%>
			<tr HEIGHT="26px">
				<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left">
					<font color="white"><%=Request("hidKoumokuNm1")%></font></td>
				<% for xIdx = 0 to xData %>
					<% for xIdx2 = 0 to (CInt(Request("hidCount1"))-1) %>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center">
						<font color="white"><%=agaryColumnI(xIdx2)%></font>
					</td>
					<% next %>
				<% next %>
			</tr>
		<% end if%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">売価</font></td>
			<% for xIdx = 0 to CInt(agintColspan-1) 
				xColumn="hidBaika" & xIdx
				if CStr(agaryBaika(xIdx))="" then
					agaryBaika(xIdx)=""				
				end if
			%>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=agaryBaika(xIdx)%></label>
					<input type="hidden" name="<%=xColumn%>" value="<%=agaryBaika(xIdx)%>"></td>
			<% next%>
		</tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">原価</font></td>
			<% for xIdx = 0 to CInt(agintColspan-1) 
				xColumn="hidGenka" & xIdx
				if CStr(agaryGenka(xIdx))="" then
					agaryGenka(xIdx)=""				
				end if
			%>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=agaryGenka(xIdx)%></label>
				<input type="hidden" name="<%=xColumn%>" value="<%=agaryGenka(xIdx)%>"></td>
			<% next%>
		</tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">原価率</font></td>
			<% for xIdx = 0 to CInt(agintColspan-1) 
				xColumn="hidGenkaRitsu" & xIdx
				if CStr(agaryBaika(xIdx))="" then
					xData=0
					agaryGenkaRitsu(xIdx)=""
				else
					xData=agaryGenkaRitsu(xIdx)
					agaryGenkaRitsu(xIdx)=agaryGenkaRitsu(xIdx) & "%"
				end if
			%>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=agaryGenkaRitsu(xIdx)%></label>
				<input type="hidden" name="<%=xColumn%>" value="<%=xData%>"></td>
			<% next%>
		</tr>
		<%
		select case Request("hidZeiKubun")
		case 0
			xData="外税"
		case 1
			xData="内税"
		case 2
			xData="非課税"
		case else
			xData=""
		end select
		%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">税区分</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=agintColspan%>">&nbsp;<label><% = xData %></label>
				<input type="hidden" name="hidZeiKubun" value="<% = Request("hidZeiKubun") %>"></td>
		</tr>
		<tr HEIGHT="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" colspan="<%=agintColspan + 1%>">
				<font color="white">新情報</font></td>
		</tr>
		<tr HEIGHT="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">予約日</font></td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=agintColspan%>">
				<%if request("hidYoyakuYear") & "/" & request("hidYoyakuMonth") & "/" & request("hidYoyakuDay") = "/99/99" then%>
				&nbsp
				<%else%>
					&nbsp;<label><%=request("hidYoyakuYear") & "/" & request("hidYoyakuMonth") & "/" & request("hidYoyakuDay")%></label>
				<%end if%>
				<input type ="hidden" name="hidYoyakuYear" value="<%=request("hidYoyakuYear")%>">
				<input type ="hidden" name="hidYoyakuMonth" value="<%=request("hidYoyakuMonth")%>">
                <input type ="hidden" name="hidYoyakuDay" value="<%=request("hidYoyakuDay")%>">
              </td></tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新売価</font></td>
			<% for xIdx = 0 to CInt(agintColspan-1)
				xColumn="hidNewBaika" & xIdx
				if CStr(agaryNewBaika(xIdx))="" then
					agaryNewBaika(xIdx)=""				
				end if
			%>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=agaryNewBaika(xIdx)%></label>
				<input type="hidden" name="<%=xColumn%>" value="<%=agaryNewBaika(xIdx)%>"></td>
			<% next%>
		</tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新原価</font></td>
			<% for xIdx = 0 to CInt(agintColspan-1) 
				xColumn="hidNewGenka" & xIdx
				if CStr(agaryNewGenka(xIdx))="" then
					agaryNewGenka(xIdx)=""				
				end if
			%>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=agaryNewGenka(xIdx)%></label>
				<input type="hidden" name="<%=xColumn%>" value="<%=agaryNewGenka(xIdx)%>"></td>
			<% next%>
		</tr>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新原価率</font></td>
			<% for xIdx = 0 to CInt(agintColspan-1) 
				xColumn="hidNewGenkaRitsu" & xIdx
				if CStr(agaryNewBaika(xIdx))="" then
					xData=0
					agaryNewGenkaRitsu(xIdx)=""
				else
					xData=agaryNewGenkaRitsu(xIdx)
					agaryNewGenkaRitsu(xIdx)=agaryNewGenkaRitsu(xIdx) & "%"
				end if
			%>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><%=agaryNewGenkaRitsu(xIdx)%></label>
				<input type="hidden" name="<%=xColumn%>" value="<%=xData%>"></td>
			<% next%>
		</tr>
		<%
		select case Request("hidNewZeiKubun")
		case 0
			xData="外税"
		case 1
			xData="内税"
		case 2
			xData="非課税"
		case else
			xData=""
		end select
		%>
		<tr height="26px">
			<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">新税区分</font></td>
			<td bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=agintColspan%>">&nbsp;<label><% = xData %></label>
				<input type="hidden" name="hidNewZeiKubun" value="<% = Request("hidNewZeiKubun") %>"></td>
		</tr>
		
		<% if Request("hidMishiyoNm") <> "" then 
			xaryMishiyo = split(Request("hidMishiyoNm"),",",Request("hidMishiyoCount"))
		%>
		<tr height="26px">
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left" rowspan="<%=Request("hidMishiyoCount")%>">
			<font color="white">未使用店舗</font></td>
			<% for xIdx = 0 to CInt(Request("hidMishiyoCount"))-1 
				if xIdx <> 0 then%>
				<tr height="26px">
			<%  end if %>	
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="<%=agintColspan%>">
			<%=xaryMishiyo(xIdx)%>
			</td></tr>
			<% next %>
		<% else
			if Request("hidMishiyoCount") = "" and agintMenuCnt <> 0 then %>
				<tr height="26px">
					<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="left" rowspan="<%=agintMenuCnt%>">
					<font color="white">未使用店舗</font></td>
					<% for xIdx = 0 to agintMenuCnt-1 
						if xIdx <> 0 then%>
						<tr height="26px">
					<%  end if %>	
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" align="left" colspan="<%=agintColspan%>">
					<%=agstrMenu(0,xIdx)%>
					</td></tr>
					<% next %>
			<% end if %>	
		<% end if %>

		<input type="hidden" name="hidGyotaiCd" value="<%=Request("hidGyotaiCd")%>">
		<input type="hidden" name="hidGroupCd" value="<%=Request("hidGroupCd")%>">
		<input type="hidden" name="hidCount1" value="<%=Request("hidCount1")%>">
		<input type="hidden" name="hidCount2" value="<%=Request("hidCount2")%>">
		<input type="hidden" name="hidSetteiCd1" value="<%=Request("hidSetteiCd1")%>">
		<input type="hidden" name="hidSetteiCd2" value="<%=Request("hidSetteiCd2")%>">
		<input type="hidden" name="hidMenuCdKeta" value="<%=Request("hidMenuCdKeta")%>">
		<input type="hidden" name="hidMishiyoData" value="<%=Request("hidMishiyoData")%>">
		<input type="hidden" name="hidMishiyoNm" value="<%=Request("hidMishiyoNm")%>">
		<input type="hidden" name="hidMishiyoCount" value="<%=Request("hidMishiyoCount")%>">
		<input type="hidden" name="hidAllCount" value="<%=Request("hidAllCount")%>">
		<input type="hidden" name="hidSubMenu" value="<%=Request("hidSubMenu")%>">
		<input type="hidden" name="hidSubMenuNum" value="<%=Request("hidSubMenuNum")%>">
		<input type="hidden" name="hidSubMenuAllCnt" value="<%=Request("hidSubMenuAllCnt")%>"> 
		<input type="hidden" name="hidCopyData" value="<%=Request("hidCopyData")%>">
		<input type="hidden" name="hidColumnIs" value="<%=Request("hidColumnIs")%>">
		<input type="hidden" name="hidColumnIIs" value="<%=Request("hidColumnIIs")%>">

	</table>
	<p>
	<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px">
		<td NOWRAP align="center">
			<input type="button" value="<% = agstrButtonNm %>" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id="button1" name="btnKakunin">
			</td>
		<td NOWRAP align="center">
			<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="button2" name="subReturn"></td>
	</table>
	</form>
	<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
		<input type="hidden" name="hidCommandPhase">
		<input type="hidden" name="selHyoujiKensuList"></form>
	</td></tr></table>
	</body>
	</html>
<%
End sub
%>

<%
function asGetIfameData()
'************************************************************************
'*  関数名　　: afGetIfameData
'*  版数　　　: 001
'*  機能概要　: インラインフレーム表示データ取得処理
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴  : 2007/10/10 Ver 7.10.1 新規作成  by Iiduka
'************************************************************************
on error resume next

	'Colspan設定
	agintColspan=CInt(Request("hidCount1"))*CInt(Request("hidCount2"))
	if CInt(Request("hidCount1")) = 0 then
		agintColspan = Request("hidCount2")
	end if
	if CInt(Request("hidCount2")) = 0 then
		agintColspan = Request("hidCount1")
	end if
	if agintColspan = 0 then
		agintColspan=1
	end if

	'表示配列作成
	agaryBaika = Split(Request("hidBaika"),",",agintColspan)
	agaryGenka = Split(Request("hidGenka"),",",agintColspan)
	agaryGenkaritsu = Split(Request("hidGenkaRitsu"),",",agintColspan)
	if Request("hidNewBaika") = "" then
		redim agaryNewBaika(0)
	else
		agaryNewBaika = Split(Request("hidNewBaika"),",",agintColspan)
	end if
	if Request("hidNewBaika") = "" then
		redim agaryNewGenka(0)
	else
		agaryNewGenka = Split(Request("hidNewGenka"),",",agintColspan)
	end if
	if Request("hidNewBaika") = "" then
		redim agaryNewGenkaritsu(0)
	else
		agaryNewGenkaritsu = Split(Request("hidNewGenkaRitsu"),",",agintColspan)
	end if
	agaryColumnI = Split(Request("hidColumnI"),",",agintColspan)
	agaryColumnII = Split(Request("hidColumnII"),",",agintColspan)	

end function
%>

<%
function afTourokuChk()
'************************************************************************
'*  関数名　　: afTourokuChk
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴  : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'*            : Rev 19.6.18  No.18_055  宅配システム軽減税率対応(s-888)  by 力久
'************************************************************************

on error resume next

	afTourokuChk = false
	
	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰ名称 FROM M_ﾒﾆｭｰ詳細"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & Request("hidGyotaiCd")  & " AND ﾒﾆｭｰCD = " & Request("txtMenuCd")

	objRS.Open xStr,objConn,3

	if err<>0 then
		call csOutputLogTxt(err.number, "afTourokuChk(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call asErrorHTML
		exit function
	end if

	if objRS.EOF = false then
		%>
		<body onload="CommandRedrawNone();">
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
					<center><font color="red" ><strong>メニューコード「<% = Request("txtMenuCd") %>」はすでに登録済みです</strong></font>
			<p>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="frmMeisai">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="hidGyotaiCd" value="<%=Request("hidGyotaiCd")%>">
					<input type="hidden" name="hidBumonCd" value="<%=Request("selBumonList")%>">
					<input type="hidden" name="hidGroupCd" value="<%=Request("hidGroupCd")%>">
					<input type="hidden" name="hidMenuCd" value="<% = Request("txtMenuCd") %>">
					<input type="hidden" name="hidMenuNm" value="<% = Request("txtMenuNm") %>">
					<input type="hidden" name="hidMenuKana" value="<% = Request("txtMenuKana") %>">
					<input type="hidden" name="hidStartYear" value="<% = Request("txtStartYear") %>">
					<input type="hidden" name="hidStartMonth" value="<% = Request("selStartMonth") %>">
					<input type="hidden" name="hidStartDay" value="<% = Request("selStartDay") %>">
					<input type="hidden" name="hidEndYear" value="<% = Request("txtEndYear") %>">
					<input type="hidden" name="hidEndMonth" value="<% = Request("selEndMonth") %>">
					<input type="hidden" name="hidEndDay" value="<% = Request("selEndDay") %>">
					<input type="hidden" name="hidItemData" value="<% = Request("txtItemData") %>">
					<input type="hidden" name="hidButtonColor" value="<% = Request("radButtonColor") %>">
					<input type="hidden" name="hidYoyakuYear" value="<% = Request("hidYoyakuYear") %>">
					<input type="hidden" name="hidYoyakuMonth" value="<% = Request("hidYoyakuMonth") %>">
					<input type="hidden" name="hidYoyakuDay" value="<% = Request("hidYoyakuDay") %>">
					<input type="hidden" name="hidCount1" value="<%=Request("hidCount1")%>">
					<input type="hidden" name="hidCount2" value="<%=Request("hidCount2")%>">
					<input type="hidden" name="hidSetteiCd1" value="<%=Request("hidSetteiCd1")%>">
					<input type="hidden" name="hidSetteiCd2" value="<%=Request("hidSetteiCd2")%>">
					<input type="hidden" name="hidMenuCdKeta" value="<%=Request("hidMenuCdKeta")%>">
					<input type="hidden" name="hidMishiyoData" value="<%=Request("hidMishiyoData")%>">
					<input type="hidden" name="hidMishiyoNm" value="<%=Request("hidMishiyoNm")%>">
					<input type="hidden" name="hidMishiyoCount" value="<%=Request("hidMishiyoCount")%>">
					<input type="hidden" name="hidAllCount" value="<%=Request("hidAllCount")%>">
					<input type="hidden" name="hidSubMenu" value="<%=Request("hidSubMenu")%>">
					<input type="hidden" name="hidSubMenuNum" value="<%=Request("hidSubMenuNum")%>">
					<input type="hidden" name="hidSubMenuAllCnt" value="<%=Request("hidSubMenuAllCnt")%>"> 	
					<input type="hidden" name="hidCopyData" value="<%=Request("hidCopyData")%>">
					<input type="hidden" name="hidColumnIs" value="<%=Request("hidColumnIs")%>">
					<input type="hidden" name="hidColumnIIs" value="<%=Request("hidColumnIIs")%>">
					<input type="hidden" name="hidZeiKubun" value="<% = Request("hidZeiKubun") %>">
					<input type="hidden" name="hidNewZeiKubun" value="<% = Request("hidNewZeiKubun") %>">
					<input type="hidden" name="hidNewTaxStartDateYear" value="<%cwStr(Request("selNewTaxStartDate_Y")) %>">
					<input type="hidden" name="hidNewTaxStartDateMonth" value="<%cwStr(Request("selNewTaxStartDate_M")) %>">
					<input type="hidden" name="hidNewTaxStartDateDay" value="<%cwStr(Request("selNewTaxStartDate_D")) %>">
					<input type="hidden" name="hidTaxKubun" value="<%cwStr(Request("selTaxKubun")) %>">
					<input type="hidden" name="hidNewTaxKubun" value="<%cwStr(Request("selNewTaxKubun")) %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1">
				</form>
				<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
					<input type="hidden" name="hidCommandPhase">
					<input type="hidden" name="selHyoujiKensuList"></form>
				</center>
			</td></tr></table>
		</body>
		</html>
		<%
		exit function
	end if

	afTourokuChk = true
	
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: afKoushinChk
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴  : 2007/10/02 Ver 7.10.1 新規作成  by Iiduka
'************************************************************************

on error resume next

	afKoushinChk = false
	
	'データ削除チェック
	xStr ="SELECT ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ詳細" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & Request("hidGyotaiCd") & " AND ﾒﾆｭｰCD = " & Request("txtMenuCd")
	objRS.Open xStr,objConn,3

	if err<>0 then
		call csOutputLogTxt(err.number, "afKoushinChk(kakunin.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfe80")
		call asErrorHTML
		exit function
	end if

	if objRS.EOF then
		%>
		<body onload="CommandRedrawNone();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%"><tr align="center"><td NOWRAP align="center">
		<center><font color="red" size="4"><strong>ﾒﾆｭｰｺｰﾄﾞ「<% = Request("txtMenuCd") %>」は、ユーザにより<br>
		すでにデータが削除されてます</strong></font>
		</center>
		<form action="command.asp" method="post" name="frmCommand" target="fraCommand" onsubmit="return false">
			<input type="hidden" name="hidCommandPhase">
			<input type="hidden" name="selHyoujiKensuList"></form>
		</td></tr></table>
		</body>
		</html>
		<%
		exit function
	end if

	afKoushinChk = true
	
end function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2007/10/01 Ver 7.10.01 新規作成  by Iiduka
'************************************************************************

	'HTML作成
	%>
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong>データベースエラー<br>(管理者に問い合わせてください)</strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>

	<%
end sub
%>