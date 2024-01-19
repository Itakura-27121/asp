<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"--> <%'VBScript標準関数ファイル（HTML用機能）'%>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: テーブルのリストを作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/05/22 Ver 001 版数を001とする  by 山村
'*  更新履歴　　　: 2004/10/08 Ver 002 FCザー対応  by 山村
'*  更新履歴      : 2010/05/10 Rev 10.5.10 SVR機能追加 by 田坂
'*  更新履歴      : 2011/03/29 Rev 11.3.29 発注テーブル対応 by 宮本
'*  更新履歴      : 2011/12/08 Rev 11.12.08 曜日選択対応 by 酒匂
'*                : Rev 16.4.7  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*                : Rev 19.8.28 No.18_015 軽減税率対応(s-57) - ②受発注：入力機能 by 鈴木
'*                : Rev 24.1.17 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 山下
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

function asSubmit(apstrNm,apstrKeyNm,apstrSearch,apstrSubNm,apstrSerch2,apstrGetu,apCombokbn,apstrTaisyo,apstrFileNm,apHacchukbn,apYobikbn,apPrivateInfoFlg,apOfficialName)
{
	frmMeisai.action='meisai.asp';
	frmMeisai.hidKeyNm.value=apstrKeyNm;
	frmMeisai.hidTblNm.value=apstrNm;
	frmMeisai.hidTblSubNm.value=apstrSubNm;
	frmMeisai.hidSearchKey.value=apstrSearch;
	frmMeisai.hidSearchKey2.value=apstrSerch2;
	frmMeisai.hidGetuKbn.value=apstrGetu;
	frmMeisai.hidCombokbn.value=apCombokbn;
	frmMeisai.hidSyukeiTaisyo.value=apstrTaisyo;
	frmMeisai.hidFileNm.value=apstrFileNm;
	frmMeisai.hidPrivateInfoFlg.value=apPrivateInfoFlg;
	frmMeisai.hidOfficialName.value=apOfficialName;
	//発注区分追加
	frmMeisai.hidHacchukbn.value=apHacchukbn;
	frmMeisai.hidYobikbn.value=apYobikbn;
	frmMeisai.submit();
}

function defaultSet()
{
	frmMeisai.action='../null.asp';
	frmMeisai.submit();
}

//-->
</script>

<%
	Dim agstrTblCnt			'ﾃｰﾌﾞﾙ数
	Dim agstrTblData()		'ﾃｰﾌﾞﾙ名
	Dim aglngIdx			'ｶｳﾝﾀ
	Dim agintMode			'ﾌｪｰｽﾞ
	Dim apstrKigyoData()
	Dim apintKigyoCnt
	
	Const MASTER_KBN = 0	'業務区分(マスタ)
	Const TRANS_KBN = 2		'業務区分(業務)
	Const VIEW_KBN = 3		'業務区分(View)
	Const KIGYO_KBN = 1		'利用区分(企業)
	Const SHIIRE_KBN = 2	'利用区分(業者)
	Const ALL_KBN = 3		'利用区分(企業&業者)
    Const CHOAI_KBN = 4		'利用区分(帳合仕入先)
	'メイン
	call asMain

	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	if cint(Session("Wk_ComType"))=cint(CON_SIIRE) then
		if not(asSetTableList(SHIIRE_KBN)) then exit sub
		agintMode = SHIIRE_KBN
	else
		'FC企業ﾏｽﾀの取得
		if Not(afGetKigyoM) then exit sub
		if not(asSetTableList(KIGYO_KBN)) then exit sub
		agintMode = KIGYO_KBN
	end if

	if Request("hidPhase")="2" then
		agintMode = KIGYO_KBN
	end if
	

	call asEditHTML()
	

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
'*  更新履歴　: 2001/05/21Ver 001 版数を001とする  by 山村
'*  更新履歴  : 2010/05/10 Rev 10.5.10 SVR機能追加 by 田坂
'*  更新履歴  : 2011/12/08 Rev 11.12.08 曜日選択対応 by 酒匂
'*            : Rev 16.4.7  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************
Dim apblnMastBtn
Dim apblnTranBtn
Dim xPhase

	if Request("hidPhase")="2" then
		apblnMastBtn = ""
		apblnTranBtn = "checked"
		xPhase=2
	else
		apblnMastBtn = "checked"
		apblnTranBtn = ""
		xPhase=1
	end if
'HTML作成
%>
<BODY>
<%
	if cint(Session("Wk_ComType"))=cint(CON_TENPO) or Right(SESSION("PROCID"),1) = "1" then 
	'店舗ログイン or FCジーログイン時
		xPhase=2
	%>
	<TABLE WIDTH=270px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=1 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>">
		<TR bgcolor="<% = MASTER_TABLE_SUBFIELD %>" height=20px>
			<TD NOWRAP align=center  width="100%">業務テーブル</TD></TR>
	</TABLE>
<%	else %>
	<TABLE WIDTH=270px ALIGN=center BORDER=1 CELLSPACING=1 CELLPADDING=1 bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>">
		<TR bgcolor="<% = MASTER_TABLE_SUBFIELD %>" height=20px>
			<TD NOWRAP align=center width="50%">
				<INPUT type="radio" id=button1 name=btnMast <%=apblnMastBtn%>
				onclick="frmChgPage.hidPhase.value=1;frmChgPage.submit();">マスタテーブル</TD>
			<TD NOWRAP align=center width="50%">
				<INPUT type="radio" id=button1 name=btnTran <%=apblnTranBtn%>
				onclick="frmChgPage.hidPhase.value=2;frmChgPage.submit();">業務テーブル</TD></TR>
	</TABLE>
<%	end if %>
	<table WIDTH="270px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<form action="list.asp" method="post" name="frmChgPage" target="fraList">
		<INPUT type="hidden" name="hidPhase" value="<%=xPhase%>"></form>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai">
<%	if Right(SESSION("PROCID"),1) = "1" then %>
    <!-- FCジーログイン時 -->
	<tr height="24px">
		<td width="23%" align="left" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">企業(R)</font></td>
		<td width="77%" align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
			<select size="1" id="KigyoCdList" name="selSerKigyo" style="WIDTH:100%" align="left" onchange="defaultSet();">
<%
		call csMakeList(apstrKigyoData,0,1,null,false,apintKigyoCnt)
%>	
			</select></td></tr>
<%	end if	%>
	<tr height="20px">
		<td width="100%" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>" colspan="2">
		<INPUT type="hidden" name="hidPhase" value="<%=xPhase%>">
			<font color="white">テーブル名称</font></td>
<%
	'結果表示
	for aglngIdx=0 to ubound(agstrTblData,2)
%>
	<tr height="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
		<td width="100%" align="left" colspan="2">&nbsp;
			<a href="javascript:asSubmit('<%cwStr(agstrTblData(0,aglngIdx)) %>',<%cwStr(agstrTblData(2,aglngIdx)) %>,'<%cwStr(agstrTblData(3,aglngIdx)) %>','<%cwStr(agstrTblData(1,aglngIdx)) %>','<%cwStr(agstrTblData(4,aglngIdx)) %>','<%cwStr(agstrTblData(5,aglngIdx)) %>','<%cwStr(agstrTblData(6,aglngIdx)) %>','<%cwStr(agstrTblData(7,aglngIdx)) %>','<%cwStr(agstrTblData(8,aglngIdx)) %>','<%cwStr(agstrTblData(9,aglngIdx)) %>','<%cwStr(agstrTblData(10,aglngIdx)) %>','<%cwStr(agstrTblData(11,aglngIdx))%>','<%cwStr(agstrTblData(1,aglngIdx)) %>');"><%cwStr(agstrTblData(1,aglngIdx)) %></a></td></tr>
<%
	next		
%>
		<INPUT type="hidden" name="hidKeyNm">
		<INPUT type="hidden" name="hidSearchKey">
		<INPUT type="hidden" name="hidSearchKey2">
		<INPUT type="hidden" name="hidGetuKbn">
		<INPUT type="hidden" name="hidTblNm">
		<INPUT type="hidden" name="hidTblSubNm">
		<INPUT type="hidden" name="hidCombokbn">
		<INPUT type="hidden" name="hidSyukeiTaisyo">
		<INPUT type="hidden" name="hidFileNm">
		<INPUT type="hidden" name="hidHacchukbn">
		<INPUT type="hidden" name="hidYobikbn">
		<INPUT type="hidden" name="hidPrivateInfoFlg">
		<INPUT type="hidden" name="hidOfficialName">
		<input type="hidden" name="rdoSyukei" value="1">
		<input type="hidden" name="rdoSettei" value="0">
		<input type="hidden" name="selTiku" value="NOSELECT">
		<input type="hidden" name="selBumon" value="999999999">
		<input type="hidden" name="hidListSub" value="0">
		</form>
	</tr>
	
</BODY>
</HTML>

<%
end sub
%>


<%
function asSetTableList(apintKbn)
'************************************************************************
'*  関数名　　: asSetTableList
'*  版数　　　: 001
'*  機能概要　: ﾃｰﾌﾞﾙｾｯﾄ
'*  引数　　　: apintKbn:利用者区分
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　　:
'*  更新履歴　: 2001/05/21 Ver 001 版数を001とする  by 山村
'*  更新履歴　: 2003/07/10 Ver 002 ソート条件変更  by 山村(最終調整 toho大森)
'*  更新履歴  : 2010/05/10 Rev 10.5.10 SVR機能追加 by 田坂
'*  更新履歴  : 2011/12/08 Rev 11.12.08 曜日選択対応 by 酒匂
'*            : Rev 16.4.7  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*            : Rev 24.1.17 V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 山下
'************************************************************************
Dim apstrResultFlg
Dim apTemp()
Dim apTempCnt
Dim apintindex

	asSetTableList=false
	
	'ﾒﾆｭｰ管理からMenuID取得
'	xstr = "select case when left(right(ﾒﾆｭｰ情報1,2),1) = '=' then " & _
'		   "right(ﾒﾆｭｰ情報1,1) else right(ﾒﾆｭｰ情報1,2) end as MenuID " & _
	
	'評価項目・値変更(汎用化) → 店舗ユーザはマスタDL不可とする－Ver 4.6.22
	xstr = "select case when M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 = 10 then " & _
		   "0 else M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 end as MenuID " & _
		   "from M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ " & _
		   "inner join M_ﾒﾆｭｰ管理 on " & _
		   "M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 " & _
		   "where M_ﾒﾆｭｰ管理.企業CD = " & Session("ComCD") & " " & _
		   "and M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = '" & Session("LogonID") & "' " & _
		   "order by MenuID"
	
	select case cfMkArraySearchData(xStr,apTempCnt,apTemp,true)
	case SQL_NG
		Call csOutputLogTxt(err.number, "asSetTableList(" & err.Description & ")" & "：" & xstr, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
		
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(1)
		exit function
	end select
	
	
	xstr = "select M_ﾒﾆｭｰ定義.ﾒﾆｭｰID from M_ﾒﾆｭｰ定義"
	
	if cint(apTemp(0,0)) <> 0 then
		xstr = xstr & " where ﾒﾆｭｰID IN (" & cint(apTemp(0,0))
		for apintindex = 1 to ubound(apTemp,2)
			xstr = xstr & "," & cint(apTemp(0,apintindex))
		next
		xstr = xstr & ")"
	end if
	
	xstr = xstr & " group by M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"

	select case cfMkArraySearchData(xStr,apTempCnt,apTemp,true)
	case SQL_NG
		Call csOutputLogTxt(err.number, "asSetTableList(" & err.Description & ")" & "：" & xStr, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
		
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(1)
		exit function
	end select
	
	'発注区分抽出処理追加
	xStr = "SELECT ﾃｰﾌﾞﾙ名,正式名称,ﾀﾞｳﾝﾛｰﾄﾞKEY,検索KEY,検索KEY2,月日区分,コンボ区分,集計対象項目,ﾌｧｲﾙ名称,発注区分,曜日区分, 個人情報含有区分 FROM M_ﾃｰﾌﾞﾙ管理 " 

    if apintKbn = SHIIRE_KBN then
    '仕入先ログイン時、帳合区分を追加
        xStr = xStr & "WHERE 利用区分 IN (" & apintKbn & "," & ALL_KBN & "," & CHOAI_KBN & ") AND ﾀﾞｳﾝﾛｰﾄﾞ区分 = 1 " 
    else
        xStr = xStr & "WHERE 利用区分 IN (" & apintKbn & "," & ALL_KBN & ") AND ﾀﾞｳﾝﾛｰﾄﾞ区分 = 1 "
    end if

	if cint(Session("Wk_ComType"))=cint(CON_TENPO) or Right(SESSION("PROCID"),1) = "1" or Right(SESSION("PROCID"),1) = "3" then
    '店舗ログイン or FCジーログイン or SVRログイン時
	    if Request("hidPhase")="2" then
	    '業務テーブル
		    xStr = xStr & "AND コンボ区分 <> 0 "
	    end if
		xStr = xStr & "AND 店区分 in (0,2) "
	else
		xStr = xStr & "AND 店区分 in (0,1) "
	end if

	xStr = xStr & "AND (業務区分 = '0' "
	for apintindex = 0 to ubound(apTemp,2)
		xStr = xStr & "or 業務区分 LIKE '%" & cstr(right("000" & cint(apTemp(0,apintindex)),3)) & "%' "
	next
	xStr = xStr & ")"
	
	if Request("hidPhase")="1" then
	'マスタテーブル
		xStr = xStr & " AND ﾃｰﾌﾞﾙ属性 = " &  MASTER_KBN
	else
	'業務テーブル
		xStr = xStr & " AND ﾃｰﾌﾞﾙ属性 in (" &  TRANS_KBN & "," & VIEW_KBN & ") "
	end if
	
	xStr = xStr & " ORDER BY left(業務区分,2),正式名称"		'ソート条件変更
	
	'検索データの取得
	apstrResultFlg = cfMkArraySearchData(xStr,agstrTblCnt,agstrTblData,true)
	
	select case apstrResultFlg
	case SQL_NG
		Call csOutputLogTxt(err.number, "asSetTableList(" & err.Description & ")" & "：" & xStr, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function	
	case SQL_DATA_DEL,SQL_DATA_NONE
		call asDisplayMsg(1)
		exit function
	case else
		
	end select
	
	asSetTableList=true
end function
%>

<%
function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　	: 2004/05/18 Ver 001 版数を001とする  by 山村
'*  更新履歴    : 2010/05/10 Rev 10.5.10 ログ出力処理追加 by 田坂
'************************************************************************
Dim xSql 
	
	afGetKigyoM = false	'戻値初期化
	
	'SQL文作成
	xSql = "SELECT M_企業.企業CD,M_企業.企業略称 FROM M_企業"
	xSql = xSql & " INNER JOIN (SELECT 企業CD FROM M_店舗 WHERE FCｵｰﾅｰ企業CD=" & Session("WK_ComCD") & ") FC_店舗"
	xSql = xSql & " ON M_企業.企業CD=FC_店舗.企業CD"
	xSql = xSql & " GROUP BY M_企業.企業CD,M_企業.企業略称" 
	xSql = xSql & " ORDER BY M_企業.企業CD" 

	'検索データの取得
	select case cfMkArraySearchData(xSql,apintKigyoCnt,apstrKigyoData,true)
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "afGetKigyoM(" & err.Description & ")" & "：" & xSql, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	end select
	
	afGetKigyoM = true	'戻値セット
	
end function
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
'*  更新履歴　: 2001/05/08 Ver 001 版数を001とする  by 山村
'************************************************************************


Dim apstrMsg
Dim apintIdx

	select case apintMsgCd
	case 1
		apstrMsg = "検索データはありませんでした"
	case 99
		apstrMsg = "処理がタイムアウトになりました時間をおいて再度実行してください"
	end select
%>
<body onload="frmCommand.submit();">
	<table width=100% height=100%>
	<form action="command.asp?hidCommandPhase=0" method="post" name="frmCommand" target="fraCommand"></form>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>
</html>
<%
	
end sub
%>

