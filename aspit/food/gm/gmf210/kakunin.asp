<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : kakunin.asp
'*  機能概要    : 業者企業食材マスタのデータ更新を確認
'*  備考        :
'*  更新履歴    : 2001/03/16 Ver 001 版数を001とする  by 白石
'*              : 2005/07/25 Rev5.7.25 配送パターン追加対応 by 安倍
'*              : 2008/12/16 Rev8.12.16 FDB関連食材項目追加対応 by 山村智
'*              : 2009/05/22 Rev9.5.22 ITFｺｰﾄﾞ追加対応 by 片平
'*              : 2009/10/20 Rev9.10.20 商品情報管理区分追加対応 by 片平
'*              : 2010/08/05 Rev10.8.5 相場品区分を非表示　by 神田
'*              : 2011/01/17 Rev 11.1.17 業者取扱開始日・業者取扱終了日追加 by 西野
'*              : Rev 13.3.5 前回店舗新売価のラベル修正 by 鈴木
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<LINK rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<title>業者食材マスタ</title>
</HEAD>

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

// ラジオボタン選択によって表示内容を変化
function asChangeTenpoBaika(apVal)
{
	var	apStr=""

	// UP率が選択されているならば
	if(apVal == 0){
		apStr="店舗UP率(%)"
	}
	else if(apVal == 1){
		apStr="店舗UP金額"
	}
	else {
		apStr="店舗売価"
	}

//	// 表示内容が変化したので表示を0に設定
//	document.frmKakunin.txtGTOldUri.value = "0.00"
	divTenpoBaika.innerText=apStr
}

// ラジオボタン選択によって表示内容を変化
function asChangeShinTenpoBaika(apVal)
{
	var	apStr=""

	// UP率が選択されているならば
	if(apVal == 0){
		apStr="店舗新UP率(%)"
	}
	else if(apVal == 1){
		apStr="店舗新UP金額"
	}
	else {
		apStr="店舗新売価"
	}

	divTenpoShinBaika.innerText=apStr
}
//-->
</script>
<%
	Dim agstrButtonname		'フォームボタン名(value)
	Dim agstrKigyoData()	'企業検索結果データ
	Dim aglntKigyoCnt		'企業検索データ総数
	Dim agstrTaniData()		'単位検索結果データ
	Dim aglntTaniCnt		'単位検索データ総数
	Dim agstrSiireData()	'仕入先検索結果データ
	Dim aglntSiireCnt		'仕入先検索データ総数
	Dim agintResultFlg		'検索結果フラグ
	Dim agstrTOldTankaKbn	'業者店舗旧単価適用区分
	Dim agstrTNewTankaKbn	'業者店舗新単価適用区分
	Dim agstrHaisoCd		'配送パターンCD
	Dim agstrHaisoNm		'配送パターン名称
	
	Dim agintFlg
	Dim agstrGSM			'エラーメッセージ		2001/12/14	miyagi
	Dim agintFDBKbn	
	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub

	'業者店舗旧単価適用区分を取得
	agstrTOldTankaKbn = Request("rdGTenpoBaika")
	'業者店舗新単価適用区分を取得
	agstrTNewTankaKbn = Request("rdGTenpoShinBaika")
	'配送パターン名称を取得
	agstrHaisoNm = Request("hidHaisoNM")
	
	if afGetFDBKbn() = false then exit sub

	Select case Request("hidPhase")
	case 7
	'削除
	agstrButtonname = "削除"
	case 8
	'登録
	agstrButtonname = "登録"
	case 9
	'更新
	agstrButtonname = "更新"
	end select
	%>
	
	<%Select case Request("hidPhase")
	case 7
	'削除%>
		<BODY onload="asChangeTenpoBaika(<%=agstrTOldTankaKbn%>);asChangeShinTenpoBaika(<%=agstrTNewTankaKbn%>);">
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
					<FORM action="meisai.asp" method="post" name="frmKoushin" target="_self">
				<P>
				<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
			<tr>
				<TD align=center>
					<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
					 onclick= "frmKoushin.button1[0].disabled=true;frmKoushin.button1[1].disabled=true;frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id=button1 name=button1></TD>
				<TD align=center>
					<input type="hidden" name="submitFlg" value="<% = Request("submitFlg") %>">
					<input type="hidden" name="delChkFlg" value="<% = Request("delChkFlg") %>" >
					<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=button2 name=button2></TD>
			</TABLE>
				<P><CENTER><FONT color=red>以下の内容を削除しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="1">
		<%
	case 8
	'登録
		'データチェック
		if not afTourokuChk(3) then exit sub
		%>
			<BODY onload="asChangeTenpoBaika(<%=agstrTOldTankaKbn%>);asChangeShinTenpoBaika(<%=agstrTNewTankaKbn%>);">
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
					<FORM action="meisai.asp" method="post" name="frmKoushin" target="_self">
				<P>
				<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
			<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
			<tr>
				<TD align=center>
					<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
					 onclick= "frmKoushin.button1[0].disabled=true;frmKoushin.button1[1].disabled=true;frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id=button1 name=button1></TD>
				<TD align=center>
					<input type="hidden" name="submitFlg" value="<% = Request("submitFlg") %>">
					<input type="hidden" name="delChkFlg" value="<% = Request("delChkFlg") %>" >
					<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=button2 name=button2></TD>
			</TABLE>
				<P><CENTER><FONT color=red>以下の内容を登録しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="3">
		<%
	case 9
	'更新
		'データチェック
		if not afKoushinChk then exit sub
		%>
			<BODY onload="asChangeTenpoBaika(<%=agstrTOldTankaKbn%>);asChangeShinTenpoBaika(<%=agstrTNewTankaKbn%>);">
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
					<FORM action="meisai.asp" method="post" name="frmKoushin" target="_self">
				<P>
				<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
			<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
			<tr>
				<TD align=center>
					<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
					 onclick= "frmKoushin.button1[0].disabled=true;frmKoushin.button1[1].disabled=true;frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id=button1 name=button1></TD>
				<TD align=center>
					<input type="hidden" name="submitFlg" value="<% = Request("submitFlg") %>">
					<input type="hidden" name="delChkFlg" value="<% = Request("delChkFlg") %>" >
					<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=button2 name=button2></TD>
			</TABLE>
				<P><CENTER><FONT color=red>以下の内容で更新しますか？</FONT></CENTER>
					<INPUT type="hidden" name="hidPhase" value="1">
		<%
	End select
	call asEdithtml
End sub
%>

<%
function afGetFDBKbn()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/01/20 Rev8.12.17 FDB関連食材追加対応 by 大庭
'************************************************************************
Dim xSql 
Dim xCnt 
Dim xTemp()
	afGetFDBKbn = false

	xSql = "select FDB使用区分 FROM M_仕入先"
	xSql = xSql & " where 仕入先CD=" & session("wk_ComCd")
	
	select case cfMkArraySearchData(xSql,xCnt,xTemp,true)
	case SQL_SUCCESS
		agintFDBKbn = xTemp(0,0)
	case SQL_DATA_NONE
		exit function
	case SQL_NG
		exit function
	end select 

	afGetFDBKbn=true
end function 
%>
<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: データ確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 白石
'*            : 2005/07/25 Rev5.7.25 配送パターン追加対応 by 安倍
'*            : 2008/12/16 Rev8.12.16 FDB関連食材項目追加対応 by 山村
'*            : 2009/05/22 Rev9.5.22 ITFｺｰﾄﾞ追加対応 by 片平
'*			  : 2011/01/17 Rev 11.1.17 業者取扱開始日・業者取扱終了日追加対応 by 西野
'************************************************************************
	Dim Idx
	Dim apstrWork
	Dim xColspan
	xColspan = 0
	
	if asGetData = false then
		exit sub
	end if 
	if Request("hidPhase") <> 8 then
		if afChkSyonin = false then
			exit sub
		end if
		xColspan = 3
	end if
	
	'HTML作成
	%>
	
	<table WIDTH="500px"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	
	<input type="hidden" name="hidGyosyaCd" value="<% = Request("hidGyosyaCd") %>">
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材コード</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;<LABEL><% = Request("hidGSyokuzaiCd") %></LABEL>
			<input type="hidden" name="hidGSyokuzaiCd" value="<%= Request("hidGSyokuzaiCd") %>">
			<input type="hidden" name="oldSyokuzaiCd" value="<% = Request("oldSyokuzaiCd") %>" >
			<input type="hidden" name="hidID" value="<% = Request("hidID") %>" >
		</td>   
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業名称</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;
<%	'		Idx = 0
	'		Do until Idx > ubound(agstrKigyoData,2)
	'			if clng(agstrKigyoData(0,Idx)) = clng(Request("hidKigyoCd")) then %>
				<% = Request("hidKigyoNm")%>
<%	'			end if 
	'			Idx = Idx + 1
	'		loop %>
			<input type="hidden" name="hidKigyoNm" value="<% = Request("hidKigyoNm") %>" >
			<input type="hidden" name="hidKigyoCd" value="<%= Request("hidKigyoCd") %>">
			<input type="hidden" name="hidInin" value="<% = Request("hidInin") %>">
		</td>
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材コード</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;<LABEL><% = Request("txtKSyokuzaiCd") %></LABEL>
			<input type="hidden" name="txtKSyokuzaiCd" value="<% =Request("txtKSyokuzaiCd") %>">
			<input type="hidden" name="hidKigyoHanei" value="<%=Request("hidKigyoHanei")%>">
		</td>  
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材名称</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;<LABEL><% = Request("txtGSyokuzaiNm") %></LABEL>
			<input type="hidden" name="txtGSyokuzaiNm" value="<% = Request("txtGSyokuzaiNm") %>">
		</td>   
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">業者食材カナ名称</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;<LABEL><% = Request("txtGSyokuzaiNmk") %></LABEL>
			<input type="hidden" name="txtGSyokuzaiNmk" value="<% = Request("txtGSyokuzaiNmk") %>">
		</td>  
		</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材名称</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;<LABEL><% = Request("txtKSyokuzaiNm") %></LABEL>
			<input type="hidden" name="txtKSyokuzaiNm" value="<% = Request("txtKSyokuzaiNm") %>">
		</td>   
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業食材カナ名称</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;<LABEL><% = Request("txtKSyokuzaiNmk") %></LABEL>
			<input type="hidden" name="txtKSyokuzaiNmk" value="<% = Request("txtKSyokuzaiNmk") %>">
		</td>   
	</tr>

	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">規格</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;<LABEL><% = Request("txtKikaku") %></LABEL>
			<input type="hidden" name="txtKikaku" value="<% = Request("txtKikaku") %>">
		</td>   
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">規格カナ名称</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;<LABEL><% = Request("txtKikakuNmk") %></LABEL>
			<input type="hidden" name="txtKikakuNmk" value="<% = Request("txtKikakuNmk") %>">
		</td>   
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">大分類</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;<LABEL><% = Request("hidDaibunruiNm") %></LABEL>
			<input type="hidden" name="selDaibunrui" value="<% = Request("selDaibunrui") %>">
		</td>   
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">中分類</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;<LABEL><% = Request("hidChubunruiNm") %></LABEL>
			<input type="hidden" name="selChubunrui" value="<% = Request("selChubunrui") %>">
		</td>   
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">取扱開始日</font></td>
<%		if  Request("hidToriFrom") = "9999/99/99" then 
			apstrWork = "　"
		else
			apstrWork = Request("hidToriFrom")
		end if
%>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = apstrWork %></LABEL>
			<input type="hidden" name="hidToriFrom" value="<% = right("0000" & Request("hidToriFrom"),10) %>">
		</td>
<%		if Request("hidPhase") <> "8" then%>
			<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">企業取扱開始日</font></td>
<%			if  Request("hidKToriFrom") = "9999/99/99" then 
				apstrWork = "　"
			else
				apstrWork = Request("hidKToriFrom")
			end if%>
			<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = apstrWork %></LABEL>
				<input type="hidden" name="hidKToriFrom" value="<% = right("0000" & Request("hidKToriFrom"),10) %>">
			</td>
<%		end if%>
	</tr>
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">取扱終了日</font></td>		
<%		if  Request("hidToriTo") = "9999/99/99" then 
			apstrWork = "　"
		else
			apstrWork = Request("hidToriTo")
		end if
%>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = apstrWork %></LABEL>
			<input type="hidden" name="hidToriTo" value="<% = right("0000" & Request("hidToriTo"),10) %>">
		</td>
<%		if Request("hidPhase") <> "8" then%>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業取扱終了日</font></td>		
<%			if  Request("hidKToriTo") = "9999/99/99" then 
				apstrWork = "　"
			else
				apstrWork = Request("hidKToriTo")
			end if
%>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = apstrWork %></LABEL>
			<input type="hidden" name="hidKToriTo" value="<% = right("0000" & Request("hidKToriTo"),10) %>">
		</td>
<%end if%>
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">単価単位</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;
<%			Idx = 0
			Do until Idx > ubound(agstrTaniData,2)
				if clng(agstrTaniData(0,Idx)) = clng(Request("selTanTani")) then %>
					<LABEL><%=agstrTaniData(1,Idx)%></LABEL>
<%				end if 
				Idx = Idx + 1
			loop %>
			<input type="hidden" name="selTanTani" value="<% = Request("selTanTani") %>">
		</td>   
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注単位</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;
<%			Idx = 0
			Do until Idx > ubound(agstrTaniData,2)
				if clng(agstrTaniData(0,Idx)) = clng(Request("selHacyuTani")) then %>
					<LABEL><%=agstrTaniData(1,Idx)%></LABEL>
<%				end if 
				Idx = Idx + 1
			loop %>
			<input type="hidden" name="selHacyuTani" value="<% = Request("selHacyuTani") %>">
		</td>   
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注入数</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;<LABEL><% = FormatNumber(Request("txtHacyuIri"),3,-1,0,-1) %></LABEL>
			<input type="hidden" name="txtHacyuIri" value="<% = Request("txtHacyuIri") %>">
		</td>   
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">消費税区分</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;
<%  		select case	Request("selSZeiKbn") 
				case "0"	%>
					<LABEL>外税</LABEL>
<%				case "1"	%>
					<LABEL>内税</LABEL>
<%				case "2"	%>
					<LABEL>非課税</LABEL>
<%			end select	%>
			<input type="hidden" name="selSZeiKbn" value="<% = Request("selSZeiKbn") %>">
		</td>   
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">発注区分</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;
<%  		select case	Request("selHacyuKbn")
				case "0"	%>
					<LABEL>通常</LABEL>
<%				case "1"	%>
					<LABEL>二次店発注</LABEL>
<%			end select	%>
			<input type="hidden" name="selHacyuKbn" value="<% = Request("selHacyuKbn") %>">
		</td> 
	</tr>  
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">物流区分</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;
<%  		select case	Request("selButuKbn")
				case "0"	%>
					<LABEL>直送</LABEL>
<%				case "1"	%>
					<LABEL>一括物流</LABEL>
<%				case "2"	%>
					<LABEL>共同配送</LABEL>
<%			end select	%>
			<input type="hidden" name="selButuKbn" value="<% = Request("selButuKbn") %>">
		</td> 
	</tr>  
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">諸口区分</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;
<%  		select case	Request("selSyokuti")
				case "0"	%>
					<LABEL></LABEL>
<%				case "1"	%>
					<LABEL>諸口</LABEL>
<%			end select	%>
			<input type="hidden" name="selSyokuti" value="<% = Request("selSyokuti") %>">
		</td> 
	</tr> 
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">相場品区分</font></td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;
<%  		select case	Request("selSoubahin")
				case "0"	%>
					<LABEL></LABEL>
<%				case "1"	%>
					<LABEL>相場品(通常)</LABEL>
<%				case "2"	%>
					<LABEL>相場品</LABEL>
<%			end select	%>
<%		if  Request("selSyokuti") = "1" then 
			apstrWork = "2"
		else
			apstrWork = Request("selSoubahin")
		end if
%>
			<input type="hidden" name="selSoubahin" value="<% = apstrWork %>">
		</td> 
	</tr> 	
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送パターン</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;
			<LABEL><% = agstrHaisoNm %></LABEL>
			<INPUT TYPE="hidden" NAME="selHaiso" VALUE="<%= Request("selHaiso") %>">
		</td>
	</tr>
<%	'add-sta 2008/12/16 FDB項目追加 T.Yamamura %>  
<% if trim(agintFDBKbn) = "1" then%>
<%'■Rev9.10.20■%>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">商品情報管理区分</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;
		<%if Request("Shohinkbn") = 0 then%>
			<LABEL>対象</LABEL>
		<%else%>
			<LABEL>対象外</LABEL>
		<%end if%>
		<input type="hidden" name="hidShohinkbn" value="<%= Request("Shohinkbn") %>">
		</td>
	</tr>
<%'■by Seike■%>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">関連商品情報</font>
		</td>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="<%=xColspan %>" >&nbsp;
		    <%if Request("txtShohinName") <> "" and Request("rdoKigyo") = 0 then%>
				<LABEL><%= Request("txtShohinName") %>&nbsp;企業毎登録</LABEL>
			<%elseif Request("txtShohinName") <> "" and Request("rdoKigyo") = 1 then%>
				<LABEL><%= Request("txtShohinName") %>&nbsp;全企業登録</LABEL>
			<%end if%>
			<input type="hidden" name="FDBShokuzaik" value="<%= Request("txtShohinName") %>">
			<input type="hidden" name="hidShohinName" value="<%= Request("txtShohinName") %>">
			<input type="hidden" name="hidMakerCd" value="<%= Request("hidMakerCd") %>">
			<input type="hidden" name="hidMakerPCd" value="<%= Request("hidMakerPCd") %>">
			<input type="hidden" name="hidCoShohin" value="<%= Request("hidCoShohin") %>">
			<input type="hidden" name="hidFDBFLG" value="<%= Request("hidFDBFLG") %>">
			<input type="hidden" name="rdoKigyo" value="<%= Request("rdoKigyo") %>">
			<input type="hidden" name="hidFDBKigyoCd" value="<%= Request("hidFDBKigyoCd") %>">
			<input type="hidden" name="hidShohinFLG" value="<%=Request("hidShohinFLG")%>">
			<% 'add-sta 2009/05/22 Katahira %>
			<input type="hidden" name="hidITFCode" value="<%= Request("hidITFCode") %>">
			<% 'add-end 2008/05/22 Katahira %>				
		</td>
	</tr>
<% end if%>	
<%	'add-end 2008/12/16 FDB項目追加 T.Yamamura %>  
	</table>
	<p>
	<table border="1" width="500px" height="1" cellspacing="1" align="center">
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">　</td>
		<td width="190px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
			<font color="white">業者情報</font>
		</td>
		<td width="190px" bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" height="26px">
			<font color="white">企業情報</font>
		</td>
	</tr>
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新単価開始日</font></td>		
<%		if  Request("hidGNTanFrom") = "9999/99/99" then 
			apstrWork = "　"
		else
			apstrWork = Request("hidGNTanFrom")
		end if
%>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = apstrWork %></LABEL>
			
		<%if agintFlg = 2 then%>
		<input type="hidden" name="hidGNTanFrom" value="<% = right("0000" & Request("hidGNTanFrom"),10) %>"></td>   
	<%		if  Request("hidNTanFrom") = "9999/99/99" then 
				apstrWork = "　"
			else
					apstrWork = Request("hidNTanFrom")
			end if
%>		<%else%>
		<input type="hidden" name="hidGNTanFrom" value="<% = right("0000" & Request("hidGNTanFrom"),10) %>"></td>   
	<%		if  Request("hidGNTanFrom") = "9999/99/99" then 
				apstrWork = "　"
			else
				apstrWork = Request("hidGNTanFrom")
			end if
%>
		<%end if%>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = apstrWork %></LABEL>
			<input type="hidden" name="hidNTanFrom" value="<% = right("0000" & Request("hidNTanFrom"),10) %>">
		</td>				
	</tr>				
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">本部売価</font></td>
		<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = FormatNumber(Request("txtGHOldUri"),2,-1,0,-1) %></LABEL>
			<input type="hidden" name="txtGHOldUri" value="<% = Request("txtGHOldUri") %>">
		</td>   
			<%if agintFlg = 2 then%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = FormatNumber(Request("hidHOldUri"),2,-1,0,-1) %></LABEL>
			<input type="hidden" name="hidHOldUri" value="<% = Request("hidHOldUri") %>">
			<%else%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = FormatNumber(Request("txtGHOldUri"),2,-1,0,-1) %></LABEL>
			<input type="hidden" name="hidHOldUri" value="<% = Request("txtGHOldUri") %>">
			<%end if%>
		</td>				
	</tr>				
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">本部新売価</font></td>
		<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = FormatNumber(Request("txtGHNewUri"),2,-1,0,-1) %></LABEL>
			<input type="hidden" name="txtGHNewUri" value="<% = Request("txtGHNewUri") %>">
		</td>   
			<%if agintFlg = 2 then%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = FormatNumber(Request("hidHNewUri"),2,-1,0,-1) %></LABEL>
			<input type="hidden" name="hidHNewUri" value="<% = Request("hidHNewUri") %>">
			<%else%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = FormatNumber(Request("txtGHNewUri"),2,-1,0,-1) %></LABEL>
			<input type="hidden" name="hidHNewUri" value="<% = Request("txtGHNewUri") %>">
			<%end if%>
		</td>				
	</tr>				
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><div id="divTenpoBaika"></font>
		</td>
		<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = FormatNumber(Request("txtGTOldUri"),2,-1,0,-1) %></LABEL>
			<input type="hidden" name="txtGTOldUri" value="<% = Request("txtGTOldUri") %>">
		</td>
			<%if agintFlg = 2 then%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = FormatNumber(Request("hidTOldUri"),2,-1,0,-1) %></LABEL>
			<input type="hidden" name="hidTOldUri" value="<% = Request("hidTOldUri") %>">
			<%else%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = FormatNumber(Request("txtGTOldUri"),2,-1,0,-1) %></LABEL>
			<input type="hidden" name="hidTOldUri" value="<% = Request("txtGTOldUri") %>">
			<%end if%>
			<input type="hidden" name="rdGTenpoBaika" value="<%= agstrTOldTankaKbn %>">
			<input type="hidden" name="rdTTenpoBaika" value="<%= Request("rdTTenpoBaika") %>">
		</td>				
	</tr>				
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><div id="divTenpoShinBaika"></font>
		</td>
		<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = FormatNumber(Request("txtGTNewUri"),2,-1,0,-1) %></LABEL>
			<input type="hidden" name="txtGTNewUri" value="<% = Request("txtGTNewUri") %>">
		</td>   
			<%if agintFlg = 2 then%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = FormatNumber(Request("hidTNewUri"),2,-1,0,-1) %></LABEL>
			<input type="hidden" name="hidTNewUri" value="<% = Request("hidTNewUri") %>">
			<%else%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = FormatNumber(Request("txtGTNewUri"),2,-1,0,-1) %></LABEL>
			<input type="hidden" name="hidTNewUri" value="<% = Request("txtGTNewUri") %>">
			<%end if%>
			<input type="hidden" name="rdGTenpoShinBaika" value="<%= agstrTNewTankaKbn %>">
			<input type="hidden" name="rdTTenpoShinBaika" value="<%= Request("rdTTenpoShinBaika") %>">
		</td>				
	</tr>				
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回新単価開始日</font></td>
<%		if  Request("hidGZenNTanFrom") = "9999/99/99" then 
			apstrWork = "　"
		else
			apstrWork = Request("hidGZenNTanFrom")
		end if
%>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = apstrWork %></LABEL>
			
		</td>				
		<%if agintFlg = 2 then%>
		<input type="hidden" name="hidGZenNTanFrom" value="<% = Request("hidZenNTanFrom") %>">
	<%		if  Request("hidZenNTanFrom") = "9999/99/99" then 
				apstrWork = "　"
			else
				apstrWork = Request("hidZenNTanFrom")
			end if
%>		<%else%>
		<input type="hidden" name="hidGZenNTanFrom" value="<% = Request("hidGZenNTanFrom") %>">
	<%		if  Request("hidGZenNTanFrom") = "9999/99/99" then 
				apstrWork = "　"
			else
				apstrWork = Request("hidGZenNTanFrom")
			end if
%>
		<%end if%>
		<td height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = apstrWork %></LABEL>
			<input type="hidden" name="hidZenNTanFrom" value="<% = Request("hidZenNTanFrom") %>">
		</td>				
	</tr>				
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回本部売価</font></td>
		<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = Request("hidGZenHOUrika") %></LABEL>
			<input type="hidden" name="hidGZenHOUrika" value="<% = Request("hidGZenHOUrika") %>">
		</td>	
			<%if agintFlg = 2 then%>			
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = Request("hidZenHOUrika") %></LABEL>		
			<input type="hidden" name="hidZenHOUrika" value="<% = Request("hidZenHOUrika") %>">
			<%else%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = Request("hidGZenHOUrika") %></LABEL>
			<input type="hidden" name="hidZenHOUrika" value="<% = Request("hidGZenHOUrika") %>">
			<%end if%>
		</td>				
	</tr>				
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回本部新売価</font></td>
		<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = Request("hidGZenHNUrika") %></LABEL>
			<input type="hidden" name="hidGZenHNUrika" value="<% = Request("hidGZenHNUrika") %>">
		</td>
			<%if agintFlg = 2 then%>	
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = Request("hidZenHNUrika") %></LABEL>
			<input type="hidden" name="hidZenHNUrika" value="<% = Request("hidZenHNUrika") %>">
			<%else%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = Request("hidGZenHNUrika") %></LABEL>
			<input type="hidden" name="hidZenHNUrika" value="<% = Request("hidGZenHNUrika") %>">
			<%end if%>
		</td>				
	</tr>				
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回店舗売価</font></td>
		<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = Request("hidGZenTOUrika") %></LABEL>
			<input type="hidden" name="hidGZenTOUrika" value="<% = Request("hidGZenTOUrika") %>">
		</td>				
			<%if agintFlg = 2 then%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = Request("hidZenTOUrika") %></LABEL>			
			<input type="hidden" name="hidZenTOUrika" value="<% = Request("hidZenTOUrika") %>">
			<%else%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = Request("hidGZenTOUrika") %></LABEL>	
			<input type="hidden" name="hidZenTOUrika" value="<% = Request("hidGZenTOUrika") %>">
			<%end if%>
		</td>				
	</tr>				
	<tr>
		<td width="120px" height="24px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">前回店舗新売価</font></td>
		<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = Request("hidGZenTNUrika") %></LABEL>
			<input type="hidden" name="hidGZenTNUrika" value="<% = Request("hidGZenTNUrika") %>">
		</td>				
		<%if agintFlg = 2 then%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = Request("hidZenTNUrika") %></LABEL>		
			<input type="hidden" name="hidZenTNUrika" value="<% = Request("hidZenTNUrika") %>">
		<%else%>
			<td align="right" width="100px" height="24px" noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<LABEL><% = Request("hidGZenTNUrika") %></LABEL>
			<input type="hidden" name="hidZenTNUrika" value="<% = Request("hidGZenTNUrika") %>">
		<%end if%>
		</td>				
	</tr>				

	<% 'add-sta 2011/03/01 doi %>
	<input type="hidden" name="hidKigyouDate" value="<%= Request("hidKigyouDate") %>">
	<% 'add-end 2011/02/01 doi %>
	
	</TABLE>
	<P>
	<TABLE align=center border=0 cellPadding=0 cellSpacing=2 width="340px">
	<tr>
		<TD align=center>
			<INPUT type="button" value="<% = agstrButtonname %>" style="HEIGHT: 25px; WIDTH: 110px"
			 onclick= "frmKoushin.button1[0].disabled=true;frmKoushin.button1[1].disabled=true;frmKoushin.hidPhase.value=<% = Request("hidPhase") %>;frmKoushin.submit();" id=button1 name=button1></TD>
		<TD align=center>
			<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=button2 name=button2></TD>
	</TABLE></FORM></TD></TR>
	</TABLE>
	</BODY>
	</HTML>
<%
End sub
%>

<%
function afTourokuChk(apintPhase)
'************************************************************************
'*  関数名　　: Sub afTourokuChk() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 白石
'*  更新履歴　: 2001/12/14 Ver 002 版数を002とする  by 宮城
'*            : 2005/07/25 Rev5.7.25 配送パターン追加対応     by 安倍
'*            : 2008/01/06 Rev8.12.16 FDB関連食材項目追加対応 by 北原
'************************************************************************
Dim xFlg
	afTourokuChk = true
	
	'データベース接続
	call cfConnectDatabase
	
	xFlg = 0
	
	'諸口・相場品使用区分のチェック	2001/12/14	miyagi
	if cint(Request("selSyokuti")) = 1 then
		if asChkSyokuchi = false then
			xFlg = 1
		end if
	else
		if cint(Request("selSoubahin")) = 2 then
			if asSoubahinShiyou = false then
				xFlg = 2
			end if
		end if
	end if
	
	
	'データ重複チェック
	xStr ="select * from M_業者企業食材" 
	xStr = xStr & " where 業者CD = " & Request("hidGyosyaCd")
	xStr = xStr & " AND 業者食材CD = '" & Request("hidGSyokuzaiCd")
	xStr = xStr & "' AND 企業CD = " & Request("hidKigyoCd")
	objRS.Open xStr,objConn
	
	if objRS.EOF=false or xFlg <> 0 then
		afTourokuChk = false
		select case xFlg
		case 0%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
			<CENTER><FONT color=red><STRONG>業者コード「<% = Request("hidGyosyaCd") %>」・業者食材コード「<% = Request("hidGSyokuzaiCd") %>」・<br>
					企業コード「<% = Request("hidKigyoCd") %>」は、すでに登録済みです</STRONG></FONT>
		<%case 1%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
			<CENTER><FONT color=red><STRONG>業者食材名称「<%=agstrGSM%>」が既に諸口として登録済みです</STRONG></FONT>
		<%case 2%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%><TR align=center><TD NOWRAP align=center>
			<CENTER><FONT color=red><STRONG><% = agstrGSM%></STRONG></FONT>
		<%end select%>	
			<P>
			<FORM action="meisai.asp" method="post" target="_self" id=form1 name="frmMeisai">
				<INPUT type="hidden" name="hidPhase" value="<%=apintPhase%>">
				<input type="hidden" name="hidID" value="<% = Request("hidID") %>" >
				<input type="hidden" name="hidGyosyaCd" value="<% = Request("hidGyosyaCd") %>">   
				<input type="hidden" name="hidGSyokuzaiCd" value="<%= Request("hidGSyokuzaiCd") %>">
				<input type="hidden" name="hidKigyoCd" value="<%= Request("hidKigyoCd") %>">
				<input type="hidden" name="hidKigyoNm" value="<% = Request("hidKigyoNm") %>" >
				<input type="hidden" name="txtKSyokuzaiCd" value="<% =Request("txtKSyokuzaiCd") %>">
				<input type="hidden" name="txtGSyokuzaiNm" value="<% = Request("txtGSyokuzaiNm") %>">
				<input type="hidden" name="txtGSyokuzaiNmk" value="<% = Request("txtGSyokuzaiNmk") %>">
				<input type="hidden" name="txtKSyokuzaiNm" value="<% = Request("txtKSyokuzaiNm") %>">
				<input type="hidden" name="txtKSyokuzaiNmk" value="<% = Request("txtKSyokuzaiNmk") %>">
				<input type="hidden" name="txtKikaku" value="<% = Request("txtKikaku") %>">
				<input type="hidden" name="txtKikakuNmk" value="<% = Request("txtKikakuNmk") %>">
				<input type="hidden" name="hidToriFrom" value="<% = right("0000" & Request("hidToriFrom"),10) %>">
				<input type="hidden" name="hidToriTo" value="<% = right("0000" & Request("hidToriTo"),10) %>">
				<input type="hidden" name="selTanTani" value="<% = Request("selTanTani") %>">
				<input type="hidden" name="selHacyuTani" value="<% = Request("selHacyuTani") %>">
				<input type="hidden" name="txtHacyuIri" value="<% = Request("txtHacyuIri") %>">
				<input type="hidden" name="selSZeiKbn" value="<% = Request("selSZeiKbn") %>">
				<input type="hidden" name="selHacyuKbn" value="<% = Request("selHacyuKbn") %>">
				<input type="hidden" name="selButuKbn" value="<% = Request("selButuKbn") %>">
				<input type="hidden" name="hidNew2From" value="<% = Request("hidNew2From") %>">
				<input type="hidden" name="sel2SiireCd" value="<% = Request("sel2SiireCd") %>">
				<input type="hidden" name="selNew2SiireCd" value="<% = Request("selNew2SiireCd") %>">
				<input type="hidden" name="hidGNTanFrom" value="<% = right("0000" & Request("hidGNTanFrom"),10) %>">   
				<input type="hidden" name="hidNTanFrom" value="<% = Request("hidNTanFrom") %>">
				<input type="hidden" name="txtGHOldUri" value="<% = Request("txtGHOldUri") %>">
				<input type="hidden" name="hidHOldUri" value="<% = Request("hidHOldUri") %>">
				<input type="hidden" name="txtGHNewUri" value="<% = Request("txtGHNewUri") %>">
				<input type="hidden" name="hidHNewUri" value="<% = Request("hidHNewUri") %>">
				<input type="hidden" name="txtGTOldUri" value="<% = Request("txtGTOldUri") %>">
				<input type="hidden" name="hidTOldUri" value="<% = Request("hidTOldUri") %>">
				<input type="hidden" name="txtGTNewUri" value="<% = Request("txtGTNewUri") %>">
				<input type="hidden" name="hidTNewUri" value="<% = Request("hidTNewUri") %>">
				<input type="hidden" name="rdGTenpoBaika" value="<% = agstrTOldTankaKbn %>">
				<input type="hidden" name="rdGTenpoShinBaika" value="<% = agstrTNewTankaKbn %>">
				<input type="hidden" name="rdTTenpoBaika" value="<% = Request("rdTTenpoBaika") %>">
				<input type="hidden" name="rdTTenpoShinBaika" value="<% = Request("rdTTenpoShinBaika") %>">
				<input type="hidden" name="hidGZenNTanFrom" value="<% = Request("hidGZenNTanFrom") %>">
				<input type="hidden" name="hidZenNTanFrom" value="<% = Request("hidZenNTanFrom") %>">
				<input type="hidden" name="hidGZenHOUrika" value="<% = Request("hidGZenHOUrika") %>">
				<input type="hidden" name="hidZenHOUrika" value="<% = Request("hidZenHOUrika") %>">
				<input type="hidden" name="hidGZenHNUrika" value="<% = Request("hidGZenHNUrika") %>">
				<input type="hidden" name="hidZenHNUrika" value="<% = Request("hidZenHNUrika") %>">
				<input type="hidden" name="hidGZenTOUrika" value="<% = Request("hidGZenTOUrika") %>">
				<input type="hidden" name="hidZenTOUrika" value="<% = Request("hidZenTOUrika") %>">
				<input type="hidden" name="hidGZenTNUrika" value="<% = Request("hidGZenTNUrika") %>">
				<input type="hidden" name="hidZenTNUrika" value="<% = Request("hidZenTNUrika") %>">
				<input type="hidden" name="selDaibunrui" value="<% = Request("selDaibunrui") %>">
				<input type="hidden" name="selChubunrui" value="<% = Request("selChubunrui") %>">
				<input type="hidden" name="selSyokuti" value="<% = Request("selSyokuti") %>">
				<input type="hidden" name="selSoubahin" value="<% = Request("selSoubahin") %>">
				<input type="hidden" name="hidKigyoHanei" value="<%=Request("hidKigyoHanei")%>">
				<input type="hidden" name="submitFlg" value="<% = Request("submitFlg") %>">
				<input type="hidden" name="hidInin" value="<% = Request("hidInin") %>">
				<input type="hidden" name="oldSyokuzaiCd" value="<% = Request("oldSyokuzaiCd") %>" >
				<%	'add-start 2009/1/6 FDB項目追加 kita %>  
				<input type="hidden" name="FDBShokuzaik" value="<%= Request("txtShohinName") %>">
				<input type="hidden" name="hidShohinName" value="<%= Request("txtShohinName") %>">
				<input type="hidden" name="hidMakerCd" value="<%= Request("hidMakerCd") %>">
				<input type="hidden" name="hidMakerPCd" value="<%= Request("hidMakerPCd") %>">
				<input type="hidden" name="hidCoShohin" value="<%= Request("hidCoShohin") %>">
				<input type="hidden" name="hidFDBFLG" value="<%= Request("hidFDBFLG") %>">
				<input type="hidden" name="rdoKigyo" value="<%= Request("rdoKigyo") %>">
				<input type="hidden" name="hidFDBKigyoCd" value="<%= Request("hidFDBKigyoCd") %>">
				<input type="hidden" name="hidShohinFLG" value="<%=Request("hidShohinFLG")%>">
			    <%	'add-end 2009/1/6 FDB項目追加 kita %> 
			     
				<% 'add-sta 2009/05/22 Katahira %>
				<input type="hidden" name="hidITFCode" value="<%= Request("hidITFCode") %>">
				<% 'add-end 2008/05/22 Katahira %>
				
				<% 'add-sta 2009/10/20 Seike %>
				<input type="hidden" name="hidShohinkbn" value="<%= Request("hidShohinkbn") %>">
				<% 'add-end 2008/10/20 Seike %>
			    
				<% 'add-sta 2011/03/01 doi %>
				<input type="hidden" name="hidKigyouDate" value="<%= Request("hidKigyouDate") %>">
				<% 'add-end 2011/02/01 doi %>

				<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=reset1 name=reset1></FORM></CENTER></TD></TR>
			</TABLE>
		</BODY>
		</HTML>
		<%
	end if
	'データベース接続解除
	call cfCloseDatabase
end function
%>

<%
function afKoushinChk()
'************************************************************************
'*  関数名　　: Sub afKoushinChk() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のチェック
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 白石
'*  更新履歴　: 2001/12/14 Ver 002 諸口・相場品使用区分チェック  by 宮城
'*			  : 2011/01/17 Rev 11.1.17 業者取扱開始日・業者取扱終了日追加対応/企業承認ﾁｪｯｸ追加 by 西野
'************************************************************************
Dim xFlg

	afKoushinChk = true
	
	agstrGSM = ""
	
	'データベース接続
	call cfConnectDatabase
	
	'データ削除チェック
	xStr ="select 業者食材CD from M_業者企業食材" 
	xStr = xStr & " where 食材ID = " & Request("hidID")
'	xStr = xStr & " where 業者CD = " & Request("hidGyosyaCd")
'	xStr = xStr & " AND 業者食材CD = '" & Request("hidGSyokuzaiCd")
'	xStr = xStr & "' AND 企業CD = " & Request("hidKigyoCd")
	objRS.Open xStr,objConn
	if objRS.EOF then
		afKoushinChk = false
		%>
		<BODY>
			<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
			<TR align=center>
				<TD NOWRAP align=center>
				<CENTER>
					<FONT color=red><STRONG>業者コード「<% = Request("hidGyosyaCd") %>」・業者食材コード「<% = Request("hidGSyokuzaiCd") %>」・<br>
					企業コード「<% = Request("hidKigyoCd") %>」は、ユーザにより<BR>
				すでにデータが削除されています</STRONG></FONT>	</CENTER></TD></TR>
			</TABLE>
			</BODY>
		</HTML>
		<%
	else
		if objRS("業者食材CD")="" or isnull(objRS("業者食材CD")) then
			'データベース接続解除
			call cfCloseDatabase			
			if Not(afTourokuChk(1)) then 
				afKoushinChk = false
				exit function	
			end if
		end if
	end if
	objRS.close
	xFlg = 0
	'諸口・相場品使用区分のチェック	2001/12/14	miyagi
	if cint(Request("selSyokuti")) = 1 then
		if asChkSyokuchi = false then
			xFlg = 1
			afKoushinChk = false
		end if
	else
		if cint(Request("selSoubahin")) = 2 then
			if asSoubahinShiyou = false then
				xFlg = 2
				afKoushinChk = false
			end if
		end if
	end if
	
	'企業更新ﾁｪｯｸ
	if asKigyoKoushinChk = false then
		xFlg = 2
		afKoushinChk = false
	end if
	
	if xFlg <> 0 then
		select case xFlg
		case 1 %>
			<BODY>
				<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
					<TR align=center><TD NOWRAP align=center>
					<CENTER><FONT color=red><STRONG>業者食材名称「<%=agstrGSM%>」が既に諸口として登録済みです</STRONG></FONT>
		<%case 2 %>
			<BODY>
				<TABLE BORDER=0 CELLSPACING=0 CELLPADDING=0 align=center height=100% width=100%>
					<TR align=center><TD NOWRAP align=center>
					<CENTER><FONT color=red><STRONG><% = agstrGSM%></STRONG></FONT>
		<%end select	%>
			<P>
			<FORM action="meisai.asp" method="post" target="_self" id=form1 name="frmMeisai">
				<INPUT type="hidden" name="hidPhase" value="1">
				<input type="hidden" name="hidID" value="<% = Request("hidID") %>" >
				<input type="hidden" name="hidGyosyaCd" value="<% = Request("hidGyosyaCd") %>">   
				<input type="hidden" name="hidGSyokuzaiCd" value="<%= Request("hidGSyokuzaiCd") %>">
				<input type="hidden" name="oldSyokuzaiCd" value="<% = Request("oldSyokuzaiCd") %>" >
				<input type="hidden" name="hidKigyoCd" value="<%= Request("hidKigyoCd") %>">
				<input type="hidden" name="hidKigyoNm" value="<% = Request("hidKigyoNm") %>" >
				<input type="hidden" name="txtKSyokuzaiCd" value="<% =Request("txtKSyokuzaiCd") %>">
				<input type="hidden" name="txtGSyokuzaiNm" value="<% = Request("txtGSyokuzaiNm") %>">
				<input type="hidden" name="txtGSyokuzaiNmk" value="<% = Request("txtGSyokuzaiNmk") %>">
				<input type="hidden" name="txtKSyokuzaiNm" value="<% = Request("txtKSyokuzaiNm") %>">
				<input type="hidden" name="txtKSyokuzaiNmk" value="<% = Request("txtKSyokuzaiNmk") %>">
				<input type="hidden" name="txtKikaku" value="<% = Request("txtKikaku") %>">
				<input type="hidden" name="txtKikakuNmk" value="<% = Request("txtKikakuNmk") %>">
				<input type="hidden" name="hidToriFrom" value="<% = right("0000" & Request("hidToriFrom"),10) %>">
				<input type="hidden" name="hidToriTo" value="<% = right("0000" & Request("hidToriTo"),10) %>">
				<input type="hidden" name="selTanTani" value="<% = Request("selTanTani") %>">
				<input type="hidden" name="selHacyuTani" value="<% = Request("selHacyuTani") %>">
				<input type="hidden" name="txtHacyuIri" value="<% = Request("txtHacyuIri") %>">
				<input type="hidden" name="selSZeiKbn" value="<% = Request("selSZeiKbn") %>">
				<input type="hidden" name="selHacyuKbn" value="<% = Request("selHacyuKbn") %>">
				<input type="hidden" name="selButuKbn" value="<% = Request("selButuKbn") %>">
				<input type="hidden" name="hidNew2From" value="<% = Request("hidNew2From") %>">
				<input type="hidden" name="sel2SiireCd" value="<% = Request("sel2SiireCd") %>">
				<input type="hidden" name="selNew2SiireCd" value="<% = Request("selNew2SiireCd") %>">
				<input type="hidden" name="hidGNTanFrom" value="<% = right("0000" & Request("hidGNTanFrom"),10) %>">   
				<input type="hidden" name="hidNTanFrom" value="<% = Request("hidNTanFrom") %>">
				<input type="hidden" name="txtGHOldUri" value="<% = Request("txtGHOldUri") %>">
				<input type="hidden" name="hidHOldUri" value="<% = Request("hidHOldUri") %>">
				<input type="hidden" name="txtGHNewUri" value="<% = Request("txtGHNewUri") %>">
				<input type="hidden" name="hidHNewUri" value="<% = Request("hidHNewUri") %>">
				<input type="hidden" name="txtGTOldUri" value="<% = Request("txtGTOldUri") %>">
				<input type="hidden" name="hidTOldUri" value="<% = Request("hidTOldUri") %>">
				<input type="hidden" name="txtGTNewUri" value="<% = Request("txtGTNewUri") %>">
				<input type="hidden" name="hidTNewUri" value="<% = Request("hidTNewUri") %>">
				<input type="hidden" name="rdGTenpoBaika" value="<% = agstrTOldTankaKbn %>">
				<input type="hidden" name="rdGTenpoShinBaika" value="<% = agstrTNewTankaKbn %>">
				<input type="hidden" name="rdTTenpoBaika" value="<% = Request("rdTTenpoBaika") %>">
				<input type="hidden" name="rdTTenpoShinBaika" value="<% = Request("rdTTenpoShinBaika") %>">
				<input type="hidden" name="hidGZenNTanFrom" value="<% = Request("hidGZenNTanFrom") %>">
				<input type="hidden" name="hidZenNTanFrom" value="<% = Request("hidZenNTanFrom") %>">
				<input type="hidden" name="hidGZenHOUrika" value="<% = Request("hidGZenHOUrika") %>">
				<input type="hidden" name="hidZenHOUrika" value="<% = Request("hidZenHOUrika") %>">
				<input type="hidden" name="hidGZenHNUrika" value="<% = Request("hidGZenHNUrika") %>">
				<input type="hidden" name="hidZenHNUrika" value="<% = Request("hidZenHNUrika") %>">
				<input type="hidden" name="hidGZenTOUrika" value="<% = Request("hidGZenTOUrika") %>">
				<input type="hidden" name="hidZenTOUrika" value="<% = Request("hidZenTOUrika") %>">
				<input type="hidden" name="hidGZenTNUrika" value="<% = Request("hidGZenTNUrika") %>">
				<input type="hidden" name="hidZenTNUrika" value="<% = Request("hidZenTNUrika") %>">
				<input type="hidden" name="selDaibunrui" value="<% = Request("selDaibunrui") %>">
				<input type="hidden" name="selChubunrui" value="<% = Request("selChubunrui") %>">
				<input type="hidden" name="selSyokuti" value="<% = Request("selSyokuti") %>">
				<input type="hidden" name="selSoubahin" value="<% = Request("selSoubahin") %>">
				<input type="hidden" name="selHaiso" value="<% = Request("selHaiso") %>">
				<input type="hidden" name="hidKigyoHanei" value="<%=Request("hidKigyoHanei")%>">
				<input type="hidden" name="submitFlg" value="<% = Request("submitFlg") %>">
				<input type="hidden" name="hidInin" value="<% = Request("hidInin") %>">
				<input type="hidden" name="hidKToriFrom" value="<% = right("0000" & Request("hidKToriFrom"),10) %>">
				<input type="hidden" name="hidKToriTo" value="<% = right("0000" & Request("hidKToriTo"),10) %>">

				<input type="hidden" name="FDBShokuzaik" value="<%= Request("txtShohinName") %>">
				<input type="hidden" name="hidShohinName" value="<%= Request("txtShohinName") %>">
				<input type="hidden" name="hidMakerCd" value="<%= Request("hidMakerCd") %>">
				<input type="hidden" name="hidMakerPCd" value="<%= Request("hidMakerPCd") %>">
				<input type="hidden" name="hidCoShohin" value="<%= Request("hidCoShohin") %>">
				<input type="hidden" name="hidFDBFLG" value="<%= Request("hidFDBFLG") %>">
				<input type="hidden" name="rdoKigyo" value="<%= Request("rdoKigyo") %>">
				<input type="hidden" name="hidFDBKigyoCd" value="<%= Request("hidFDBKigyoCd") %>">
				<input type="hidden" name="hidShohinFLG" value="<%=Request("hidShohinFLG")%>">
				<input type="hidden" name="hidITFCode" value="<%= Request("hidITFCode") %>">

				<% 'add-sta 2011/03/01 doi %>
				<input type="hidden" name="hidKigyouDate" value="<%= Request("hidKigyouDate") %>">
				<% 'add-end 2011/02/01 doi %>
				<INPUT type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id=reset1 name=reset1></FORM></CENTER></TD></TR>
				</TD></TR>
			</TABLE>
		</BODY>
		</HTML>

<%	
	end if
	'データベース接続解除
	call cfCloseDatabase			
	
end function

function asGetData()
'************************************************************************
'*  関数名　　: Sub asGetData() 
'*  版数　　　: 001
'*  機能概要　: 明細用のデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/16 Ver 001 版数を001とする  by 白石
'************************************************************************

	asGetData = false
' 企業データの取得
	'SQL文
	xStr = "select 企業CD,企業略称 from M_企業 order by 企業CD" 
	
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aglntKigyoCnt,agstrKigyoData,True)
		
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		 call asDisplayMsg(1)
		 exit function
	case SQL_NG
	'Dbエラー時処理
		 call asDisplayMsg(99)
		 exit function
	end select
' 単位データの取得
	'SQL文
	xStr = "select 単位CD,単位名称 from M_単位 order by 単位CD" 
	
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aglntTaniCnt,agstrTaniData,True)
		
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		 call asDisplayMsg(2)
		 exit function
	case SQL_NG
	'Dbエラー時処理
		 call asDisplayMsg(99)
		 exit function
	end select
' 仕入先データの取得
	'SQL文
	xStr = "select 仕入先CD,仕入先略称 from M_仕入先 order by 仕入先CD" 
	
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,aglntSiireCnt,agstrSiireData,True)
		
	select case agintResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		 call asDisplayMsg(3)
		 exit function
	case SQL_NG
	'Dbエラー時処理
		 call asDisplayMsg(99)
		 exit function
	end select
	asGetData = true
end function

function afChkSyonin()
'************************************************************************
'*  関数名　　: function afChkSyonin() 
'*  版数　　　: 001
'*  機能概要　: 承認済みで相場品=2かどうか
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　	 : 2002/03/16 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintCnt

		afChkSyonin = false
		
		xStr = "select 相場品区分 from M_業者企業食材 " & _
				" WHERE (企業反映日付 Is Not Null OR 企業反映日付 <> '')" & _
				" and 企業CD= " & Request("hidKigyoCd") & " " & _
				" and 業者CD = " & Request("hidGyosyaCd") & "" & _
				" and 食材ID = " & Request("hidID")
		select case cfGetSearchData(xStr,apintCnt,True)
		case SQL_NG
		'エラー
			exit function
		case SQL_DATA_NONE
		'検索データ無し
			agintFlg = 0
		case SQL_SUCCESS
			
			if isnull(apintCnt) = true or apintCnt = "" then
				agintFlg = 0
			else
				if cint(apintCnt) = 2 and Request("selSoubahin") = 2 then
					agintFlg = 1
				else
					agintFlg = 2
				end if
			end if
			
		end select
		
		afChkSyonin = True
		
end function

function asChkSyokuchi()
'************************************************************************
'*  関数名　　: function asChkSyokuchi() 
'*  版数　　　: 001
'*  機能概要　: 諸口の重複チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: データベース接続後のみ有効
'*  更新履歴　: 2001/12/12 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrsql 

	'agstrGSM = ""
	asChkSyokuchi = false
	asChkSyokuchi = true
	
	exit function

	if Request("selDaibunrui")<>"NOSELECT" then 
		apstrsql = "select 企業CD,業者食材名称 from M_業者企業食材"
		apstrsql = apstrsql & " where 業者CD = " & Request("hidGyosyaCd") & ""
		apstrsql = apstrsql & " AND 企業CD = " & Request("hidKigyoCd")  &""
		apstrsql = apstrsql & " AND 諸口区分 = 1"
		apstrsql = apstrsql & " AND 大分類CD = " & Request("selDaibunrui")
		apstrsql = apstrsql & " AND 業者食材CD <> '" & Request("hidGSyokuzaiCd") & "'"
		objRS.Open apstrsql,objConn
		if objRS.EOF = false then
			agstrGSM = objRS("業者食材名称")
			objRS.close
			exit function
		end if
		objRS.close
	end if
	asChkSyokuchi = true
end function

function asSoubahinShiyou()
'************************************************************************
'*  関数名　　: function asSoubahinShiyou() 
'*  版数　　　: 001
'*  機能概要　: 相場品使用区分チェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: データベース接続後のみ有効
'*  更新履歴　: 2001/12/14 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrsql 

	'agstrGSM = ""
	asSoubahinShiyou = false
	apstrsql = "select 相場品使用区分 from M_企業仕入先 "
	apstrsql = apstrsql & " where 仕入先CD = " & Request("hidGyosyaCd") & ""
	apstrsql = apstrsql & " AND 企業CD = " & Request("hidKigyoCd")
	
	objRS.Open apstrsql,objConn
	if objRS.EOF then
		'agstrGSM = "企業仕入先マスタが他のユーザにより削除されています"
		'objRS.close
		'exit function
	else
		if cint(objRS("相場品使用区分")) = 0 then
			agstrGSM = "相場品使用区分が「使用不可」のため「相場品」の登録はできません"
			objRS.close
			exit function
		end if
	end if
	objRS.close
	asSoubahinShiyou = true
end function

function asKigyoKoushinChk()
'************************************************************************
'*  関数名　　: function asSyoninCheck() 
'*  版数　　　: 001
'*  機能概要　: 食材情報更新中に企業側からの更新の有無を判定する
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*            : 2011/02/04 Rev11.11.17 企業情報と業者情報の統一性を図る為 by 西野
'************************************************************************
Dim apstrsql 
	
	'agstrGSM = ""
	asKigyoKoushinChk = false
	
	'画面起動時には企業未承認の場合
	if cstr(Request("hidKigyouDate")) = "" then
		apstrsql = "select 業者食材CD from M_業者企業食材 "
		apstrsql = apstrsql & " where 業者CD = " & Request("hidGyosyaCd") & ""
		apstrsql = apstrsql & "   and 企業CD = " & Request("hidKigyoCd")
		apstrsql = apstrsql & "   and 業者食材CD = '" & Request("hidGSyokuzaiCd") & "'"
		apstrsql = apstrsql & "   and (企業反映日付 IS NOT NULL or 企業反映日付 <> '')"
	
		objRS.Open apstrsql,objConn
		if objRS.EOF = false then
			agstrGSM = "他ユーザからの更新があった為、更新できません"
			objRS.close
			exit function
		end if
		objRS.close
	end if
	
	asKigyoKoushinChk = true

end function
%>