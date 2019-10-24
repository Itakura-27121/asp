<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : selTenpo.asp
'*  機能概要　　　: 使用食材選択支援Window
'*  備考　　　　　:
'*  更新履歴　　　: 2004/01/29 Ver 001 版数を001とする  by 山村
'*  更新履歴　　　: 2004/10/06 Ver 002 店舗登録がない場合の業態設定のバグ修正  by 山村
'*　更新履歴　　　: 2011/01/11 Rev 11.1.11 食材関連対応 by 神田
'************************************************************************
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
<TITLE>業態/店舗選択入力支援</TITLE>
</HEAD>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

function ajSetTenpo(pCtlNm,pSubCtlNm)
{
	if (pCtlNm.value==0){
		pCtlNm.value=1;}
	else{
		pCtlNm.value=0;}
}

function ajChngeColorT(pCtlNm,pSubCtlNm,pIdNm)
{
	if (pCtlNm.value!=0 || pSubCtlNm.value!=0){
		pIdNm.style.backgroundColor="LightGrey";}
	else{
		pIdNm.style.backgroundColor="<% = SUBWIN_TABLE_FIELD %>";}
}

function ajChngeColorG(pCtlNm,pCnt,pStaId)
{
var xjdx
	for (xjdx=pStaId;xjdx<pCnt+pStaId;xjdx++){
		if (pCtlNm.value!=0 || frmSel.elements["hidTenpo" + xjdx].value!=0){
			ajChgColor(document.all("bgColor" + xjdx),"LightGrey");
			}
		else{
			ajChgColor(document.all("bgColor" + xjdx),"<% = SUBWIN_TABLE_FIELD %>");
			}
	}
}

function ajChgColor(pEle,pColor)
{
	pEle.style.backgroundColor=pColor;
}

function ajSetSel()
{
var xjdx;
var xjdx2;
<%	if Request("hidSyokuKbn")<>"1" then	%>

	if (frmSel.hidGyotaiCnt.value==0){
		if (frmSel.hidGyotai0.value!=0){
			opener.frmKakunin.selGyotaiSyokuzai[0].selected=false;
			opener.frmKakunin.hidGyotaiSelectFlg.value='';
		}else{
			opener.frmKakunin.selGyotaiSyokuzai[0].selected=true;
			opener.frmKakunin.hidGyotaiSelectFlg.value='selected';
		}
	}else{
		for (xjdx=0;xjdx<=frmSel.hidGyotaiCnt.value;xjdx++){
			for (xjdx2=0;xjdx2<=frmSel.hidGyotaiCnt.value;xjdx2++){
				if (frmSel.elements["chkGyotai"+xjdx].value==opener.frmKakunin.selGyotaiSyokuzai[xjdx2].value){
					if (frmSel.elements["hidGyotai"+xjdx].value!=0){
						opener.frmKakunin.selGyotaiSyokuzai[xjdx2].selected=false;
						opener.frmKakunin.hidGyotaiSelectFlg[xjdx2].value='';
						}
					else{
						opener.frmKakunin.selGyotaiSyokuzai[xjdx2].selected=true;
						opener.frmKakunin.hidGyotaiSelectFlg[xjdx2].value='selected';
						}
					break;
				}
			}
		}
	}
<%	end if	%>
<%	if Request("hidSyokuKbn")<>"0" then	%>
	if (frmSel.hidTenpoCnt.value==0){
		if (frmSel.hidTenpo0.value!=0){
			opener.frmKakunin.selTenpoSyokuzai[0].selected=false;
			opener.frmKakunin.hidTenpoSelectFlg.value='';
		}else{
			opener.frmKakunin.selTenpoSyokuzai[0].selected=true;
			opener.frmKakunin.hidTenpoSelectFlg.value='selected';
		}
	}else{
		for (xjdx2=0;xjdx2<opener.frmKakunin.selTenpoSyokuzai.length;xjdx2++){
			for (xjdx=0;xjdx<=frmSel.hidTenpoCnt.value;xjdx++){
				if (frmSel.elements["chkTenpo"+xjdx].value==opener.frmKakunin.selTenpoSyokuzai[xjdx2].value){
					if (frmSel.elements["hidTenpo"+xjdx].value!=0){
						opener.frmKakunin.selTenpoSyokuzai[xjdx2].selected=false;
						opener.frmKakunin.hidTenpoSelectFlg[xjdx2].value='';
						}
					else{
						opener.frmKakunin.selTenpoSyokuzai[xjdx2].selected=true;
						opener.frmKakunin.hidTenpoSelectFlg[xjdx2].value='selected';
						}
					break;
				}
			}
		}
	}
<%	end if	%>
	window.close();
}

//-->
</script>

<%
Dim apSyokuKbn		'食材使用選択区分
Dim apTenpo()
Dim apTenpoCnt

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if
	
Sub asMain()
'メイン処理
Dim xSql

	xSql = " SELECT M_業態.業態CD,M_業態.業態名称,IsNull(M_店舗.店舗CD,0)"
	xSql = xSql & ",IsNull(M_店舗.店舗名称,''),IsNull(WK_業態店舗数.CNT,0)"
	xSql = xSql & ",IsNull(WK_業態食材.企業CD,0),IsNull(WK_店舗食材.企業CD,0) FROM M_業態"
	xSql = xSql & " LEFT JOIN M_店舗 ON M_業態.企業CD=M_店舗.企業CD AND M_業態.業態CD=M_店舗.業態CD"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,Count(店舗CD) AS CNT,業態CD FROM M_店舗 WHERE 企業CD=" & Session("WK_ComCd") 
	xSql = xSql & "            GROUP BY 企業CD,業態CD) WK_業態店舗数"
	xSql = xSql & " ON M_店舗.企業CD=WK_業態店舗数.企業CD AND M_店舗.業態CD=WK_業態店舗数.業態CD"
	if Request("hidSyokuKbn")="1" then
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & Session("WK_ComCd") 
		xSql = xSql & " AND 区分=0 AND 企業食材CD='" & Request("hidSyokuzaiCd") & "'"
		xSql = xSql & ") WK_業態食材 ON M_業態.企業CD=WK_業態食材.企業CD AND M_業態.業態CD=WK_業態食材.KeyCD"
	else
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_業態 WHERE 企業CD=" & Session("WK_ComCd") 
		if Request("selGyotaiSyokuzai")<>"" then
			xSql = xSql & " AND 業態CD Not In (" & Request("selGyotaiSyokuzai") & ")"
		end if
		xSql = xSql & ") WK_業態食材 ON M_業態.企業CD=WK_業態食材.企業CD AND M_業態.業態CD=WK_業態食材.業態CD"
	end if
	if Request("hidSyokuKbn")="0" then
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_使用食材選択 WHERE 企業CD=" & Session("WK_ComCd") 
		xSql = xSql & " AND 区分=1 AND 企業食材CD='" & Request("hidSyokuzaiCd") & "'"
		xSql = xSql & ") WK_店舗食材 ON M_店舗.企業CD=WK_店舗食材.企業CD AND M_店舗.店舗CD=WK_店舗食材.KeyCD"
	else
		xSql = xSql & " LEFT JOIN (SELECT * FROM M_店舗 WHERE 企業CD=" & Session("WK_ComCd") 
		if Request("selTenpoSyokuzai")<>"" then
			xSql = xSql & " AND 店舗CD Not In (" & Request("selTenpoSyokuzai") & ")"
		end if
		xSql = xSql & ") WK_店舗食材 ON M_店舗.企業CD=WK_店舗食材.企業CD AND M_店舗.店舗CD=WK_店舗食材.店舗CD"
	end if
	xSql = xSql & " WHERE M_業態.企業CD=" & Session("WK_ComCd") 
	xSql = xSql & " ORDER BY M_業態.業態CD,M_店舗.店舗CD"

	Select Case cfMkArraySearchData(xSql,apTenpoCnt,apTenpo,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	    call csOutputLogTxt(err.number, "(selTenpo.asp):DATA_NONE【SQL】" & xSql, "Error","gmf430")
		call asDispHTML(SQL_DATA_NONE)
	case SQL_NG
	'エラー
	    call csOutputLogTxt(err.number & err.Description, "(selTenpo.asp)【SQL】" & xSql, "Error","gmf430")
		call asDispHTML(SQL_NG)
	case else
		apSyokuKbn = Request("hidSyokuKbn")
		call asEditHTML
	end select
	
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/01/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim xGyoCnt
Dim xKeyCd
Dim xCheck
Dim xBgColor

%>

<body>

	<table>
	<tr height="20px">
		<td width="30px" bgcolor="LightGrey">&nbsp;</td>
		<td width="220px"><font color="red"><b>&nbsp;使用できない店舗</b></font></td>
		<td width="50px">
			<input type="button" name="btnSousin" value="閉じる" style="width:50px"onclick="window.close();"></td>
		<td width="50px">
			<input type="button" name="btnSousin" value="設定" style="width:40px"onclick="ajSetSel();"></td></tr>
	</table>
		
	<table BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<form action="selTenpo.asp" method="post" name="frmSel" target="_self" onsubmit="return false">
	<TR height="20px" align="center" bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<TD width="350px" colspan="2"><FONT color="white">食材名</FONT></TD></tr>
	<TR height="20px" align="center" bgcolor=<% = SUBWIN_TABLE_FIELD %>>
		<TD width="350px" colspan="2"><%=Request("txtSyokuzaiNM")%></TD></tr>
	<TR height="20px" align="center" bgcolor=<% = SUBWIN_TABLE_TITLE %>>
		<input type="hidden" name="hidSyokuKbn" value="<%=Request("hidSyokuKbn")%>">
		<TD width="150px"><FONT color="white">業態名</FONT></TD>
		<TD width="200px"><FONT color="white">店舗名</FONT></TD></TR>
<%
	xGyoCnt=-1
	for xIdx=0 to ubound(apTenpo,2)
%>
	<TR height="20px" align="left" bgcolor=<% = SUBWIN_TABLE_FIELD %>>
<%
		if cstr(xKeyCd)<>cstr(apTenpo(0,xIdx)) then
			xGyoCnt=xGyoCnt+1
			if cstr(apTenpo(5,xIdx))<>"0" then
				xCheck=""
			else
				xCheck="checked"
			end if
%>
		<TD width="150px" rowspan="<%=apTenpo(4,xIdx)%>">
<%			if Request("hidSyokuKbn")<>"1" then	%>
				<input type="checkbox" value="<%=apTenpo(0,xIdx)%>" name="chkGyotai<%=xGyoCnt%>" <%=xCheck%> 
				onclick="ajSetTenpo(frmSel.hidGyotai<%=xGyoCnt%>,frmSel.hidTenpo<%=xIdx%>);
						 ajChngeColorG(hidGyotai<%=xGyoCnt%>,<%=apTenpo(4,xIdx)%>,<%=xIdx%>);">
<%			end if	%>
				<input type="hidden" value="<%=apTenpo(5,xIdx)%>" name="hidGyotai<%=xGyoCnt%>"><%=apTenpo(1,xIdx)%></TD>
<%		end if
		if cstr(apTenpo(6,xIdx))<>"0" then
			xCheck=""
		else
			xCheck="checked"
		end if
		if cstr(apTenpo(6,xIdx))<>"0" or cstr(apTenpo(5,xIdx))<>"0" then 
			xBgColor="LightGrey"
		else
			xBgColor=SUBWIN_TABLE_FIELD
		end if
%>		
		<TD width="200px" bgcolor=<% = xBgColor %> id="bgColor<%=xIdx%>">
<%			if Request("hidSyokuKbn")<>"0" then	
				if cint(apTenpo(2,xIdx))<>0 then	%>
				<input type="checkbox" value="<%=apTenpo(2,xIdx)%>" name="chkTenpo<%=xIdx%>" <%=xCheck%> 
				 onclick="ajSetTenpo(frmSel.hidTenpo<%=xIdx%>,frmSel.hidGyotai<%=xGyoCnt%>);ajChngeColorT(frmSel.hidTenpo<%=xIdx%>,frmSel.hidGyotai<%=xGyoCnt%>,bgColor<%=xIdx%>);">
<%				else	%>	
				<input type="hidden" value="" name="chkTenpo<%=xIdx%>">
<%				end if	
			end if	%>
				<input type="hidden" value="<%=apTenpo(6,xIdx)%>" name="hidTenpo<%=xIdx%>">
<%				if cint(apTenpo(2,xIdx))<>0 then
					Response.Write apTenpo(3,xIdx)
				else
					Response.Write "<font color=red>登録店舗無し</font>"
				end if
%>				</TD></TR>
<%		xKeyCD=apTenpo(0,xIdx)
	next	
%>		
		<input type="hidden" value="<%=xGyoCnt%>" name="hidGyotaiCnt">
		<input type="hidden" value="<%=xIdx-1%>" name="hidTenpoCnt">
	</form></table>
</body>
</html>
<%
end Sub
%>


<%
Sub asDispHTML(apintCd)
'************************************************************************
'*  関数名　　: asDispHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　:
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg
			
	Select Case clng(apintCd)

	case SQL_DATA_NONE
		apstrMsg = "店舗マスタが削除されています"
	Case SQL_NG
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select	
	

%>
<body>
<form action="Javascript:window.close();" method="POST" name="frmClose" target="_parent" onsubmit="return false">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width=*>
	<tr align="center">
		<td NOWRAP align="center">
		<center><font color="red"><strong><%=apstrMsg%></strong></font></center>
		</td></tr></table>
	</form>
</body>
</html>
<%
End sub
%>