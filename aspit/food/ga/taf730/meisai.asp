<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　	  : 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<%=SELL_STYLESHEET%>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//-->
</script>

</head>

<%
Dim aplngKigyoCd				'企業CD
Dim apintTenpoCd				'店舗CD

Dim apstrUriageDate			    '売上日

Dim apstrDataTbl()				'売上分類データ格納配列
Dim apintDataCnt				'売上分類データ件数
Dim apstrMstData()				'売上分類マスタ格納配列
Dim apintMstDataCnt				'売上分類マスタ件数
Dim apstrHUriageData()	    	'日別売上データ格納配列
Dim apintHUriageCnt				'日別売上データ件数
Dim apTBunruiFlg                'フラグ⇒1:店舗専用分類のみ

Dim apintRowCnt					'画面上表示件数
 
	'メイン
	call asMain
	

sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	aplngKigyoCd = Session("wk_ComCD")
	apintTenpoCd = Request("selTenpoList")
	apstrUriageDate = Request("selUriageYear") & "/" & Request("selUriageMonth") & "/" & Request("selUriageDay")
	apTBunruiFlg = Request("hidTBunruiFlg")
	
	'データベース接続
	if not cfConnectDatabase() then exit sub
	
	select case Request("hidPhase")
	case "0"
	
	'①画面表示
	
		'売上分類データ取得
		if not afGetData() then exit sub	
	
		'日別売上データ取得
		if not afGetHUriage() then exit sub
		
		'HTML作成
		call asEditHtml()
		
	case else
		
	'②登録・更新処理
		if afDBKoushin = true then
			call asDisplayMsg(SQL_SUCCESS)
		end if
	end select
	
	'データベース切断
	call cfCloseDatabase

End sub
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: 売上分類データ取得
'*  引数　　　: 
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
Dim xIdx2
Dim xMstData()				'マスタ格納配列（全分類）
Dim xMstDataCnt				'マスタ格納配列
Dim xBumonCount				'部門単位の分類マスタ数
Dim xBumon
Dim xUBunrui

afGetData = false

	'売上分類マスタ取得
	if apTBunruiFlg = 0 then
		'【部門単位の分類マスタ】
		xSql = "(select 0,M_部門.店舗CD,M_部門.部門CD,M_部門.部門名称"
		xSql = xSql & ",isnull(M_売上分類.売上分類CD,0),isnull(M_売上分類.売上分類名称,'')"
		xSql = xSql & " from M_部門 inner join M_売上分類 "
		xSql = xSql & " on M_部門.企業CD=M_売上分類.企業CD"
		xSql = xSql & " and M_部門.店舗CD=M_売上分類.店舗CD"
		xSql = xSql & " and M_部門.部門CD=M_売上分類.部門CD"
		xSql = xSql & " where M_部門.企業CD=" & aplngKigyoCd
		xSql = xSql & "   and M_部門.店舗CD=" & apintTenpoCd
		if InStr(Request("selBumonList"),"NOSELECT") = 0 then	'選択無し以外
			xSql = xSql & "  and M_部門.部門CD in (" & Request("selBumonList") & ") "
		end if
		'【店舗単位の分類マスタ】
		xSql = xSql & " union"
		xSql = xSql & " select 1,M_部門.店舗CD,M_部門.部門CD,M_部門.部門名称"
		xSql = xSql & " ,M_売上分類共通.売上分類CD,M_売上分類共通.売上分類名称"
		xSql = xSql & " from M_部門 "
		xSql = xSql & " inner join (select 企業CD,店舗CD,部門CD,売上分類CD,売上分類名称 from M_売上分類"
		xSql = xSql & "  where 企業CD=" & aplngKigyoCd
		xSql = xSql & "    and 店舗CD=" & apintTenpoCd
		xSql = xSql & "    and 部門CD=0) M_売上分類共通"
		xSql = xSql & " on M_部門.企業CD = M_売上分類共通.企業CD"
		xSql = xSql & " and M_部門.店舗CD = M_売上分類共通.店舗CD"
		
		xSql = xSql & " where M_部門.企業CD=" & aplngKigyoCd
		xSql = xSql & "   and M_部門.店舗CD=" & apintTenpoCd
		if InStr(Request("selBumonList"),"NOSELECT") = 0 then	'選択無し以外
			xSql = xSql & "  and M_部門.部門CD in (" & Request("selBumonList") & ") "
		end if
		xSql = xSql & ")"
		
		xSql = xSql & " order by 2,3,5,1"
	else
		'【店舗単位の分類マスタ】
		xSql = xSql & " select 1,店舗CD,0,0,売上分類CD,売上分類名称"
		xSql = xSql & " from M_売上分類 "
		xSql = xSql & "  where 企業CD=" & aplngKigyoCd
		xSql = xSql & "    and 店舗CD=" & apintTenpoCd
		xSql = xSql & "    and 部門CD=0"
		xSql = xSql & " order by 2,5"
	end if
	
	Select Case cfMkArraySearchData(xSql,xMstDataCnt,xMstData,false)

	case SQL_NG
		call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf730")	
		call asDisplayMsg(SQL_NG)
		exit function
	case SQL_DATA_NONE
		call asDisplayMsg(3)
		exit function
	end select
	
	apintMstDataCnt = 0
	Redim apstrMstData(5,xMstDataCnt - 1)
	if xMstData(0,xIdx) = "0" then
		xBumon=xMstData(2,0)
		xUBunrui=xMstData(4,0)
	else
		xBumon=0
		xUBunrui=0
	end if
	for xIdx = 0 to xMstDataCnt - 1
		if xMstData(0,xIdx) = "0" then '部門分類
			if xMstData(4,xIdx) <> "0" then
				apstrMstData(0,apintMstDataCnt) = xMstData(2,xIdx) '部門CD
				apstrMstData(1,apintMstDataCnt) = xMstData(3,xIdx) '部門名称
				apstrMstData(2,apintMstDataCnt) = xMstData(4,xIdx) '売上分類CD
				apstrMstData(3,apintMstDataCnt) = xMstData(5,xIdx) '売上分類名称
				apintMstDataCnt = apintMstDataCnt + 1
			end if
		else
			if CStr(xBumon) <> CStr(xMstData(2,xIdx)) or CStr(xUBunrui) <> CStr(xMstData(4,xIdx)) then
				apstrMstData(0,apintMstDataCnt) = xMstData(2,xIdx) '部門CD
				apstrMstData(1,apintMstDataCnt) = xMstData(3,xIdx) '部門名称
				apstrMstData(2,apintMstDataCnt) = xMstData(4,xIdx) '売上分類CD
				apstrMstData(3,apintMstDataCnt) = xMstData(5,xIdx) '売上分類名称
				apintMstDataCnt = apintMstDataCnt + 1				'apTBunruiFlg = 0
			end if
		end if
		xBumon = xMstData(2,xIdx)
		xUBunrui = xMstData(4,xIdx)
	next
	

	xSql = "select 部門CD,売上分類CD,客数,金額"
	xSql = xSql & " from A_日別売上分類F"
	xSql = xSql & " where 企業CD=" & aplngKigyoCd
	xSql = xSql & "   and 店舗CD=" & apintTenpoCd

	if apTBunruiFlg = "1" then
		xSql = xSql & "  and 部門CD = 0 "
	else
		if InStr(Request("selBumonList"),"NOSELECT") = 0 then	'選択無し以外
			xSql = xSql & "  and 部門CD in (" & Request("selBumonList") & ") "
		else
			xSql = xSql & "  and 部門CD <> 0 "
		end if 
	end if
	
	xSql = xSql & "  and 売上日='" & apstrUriageDate & "'"

	Select Case cfMkArraySearchData(xSql,apintDataCnt,apstrDataTbl,false)

	case SQL_NG
		call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf730")	
		call asDisplayMsg(SQL_NG)
		exit function
	end select

	for xIdx = 0 to apintMstDataCnt - 1
		for xIdx2 = 0 to apintDataCnt - 1
			if apTBunruiFlg = "0" then
				if CStr(apstrDataTbl(0,xIdx2)) = CStr(apstrMstData(0,xIdx)) and _
					CStr(apstrDataTbl(1,xIdx2)) = CStr(apstrMstData(2,xIdx)) then
					apstrMstData(4,xIdx) = apstrDataTbl(2,xIdx2) '客数
					apstrMstData(5,xIdx) = apstrDataTbl(3,xIdx2) '金額
					xIdx2 = apintDataCnt + 1
				else
					apstrMstData(4,xIdx) = "" '客数
					apstrMstData(5,xIdx) = "" '金額	
				end if
			else
				if CStr(apstrDataTbl(1,xIdx2)) = CStr(apstrMstData(2,xIdx)) then
					apstrMstData(4,xIdx) = apstrDataTbl(2,xIdx2) '客数
					apstrMstData(5,xIdx) = apstrDataTbl(3,xIdx2) '金額
					xIdx2 = apintDataCnt + 1
				else
					apstrMstData(4,xIdx) = "" '客数
					apstrMstData(5,xIdx) = "" '金額	
				end if
			end if
		next
	next

afGetData = true

end function
%>

<%
function afGetHUriage()
'************************************************************************
'*  関数名　　: afGetHUriage() 
'*  版数　　　: 001
'*  機能概要　: 日別売上データ取得
'*  引数　　　: 
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/06/17 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
Dim xSql

afGetHUriage = false

	xSql = "select 客数,総売上"
	xSql = xSql & ",case when 総売上=0 then 0 else (case when 客数=0 then 0 else 総売上/客数 end) end "
	xSql = xSql & " from A_日別売上F"
	xSql = xSql & " where 企業CD=" & aplngKigyoCd
	xSql = xSql & "   and 店舗CD=" & apintTenpoCd
	xSql = xSql & "  and 売上日='" & apstrUriageDate & "'"
	
	Select Case cfMkArraySearchData(xSql,apintHUriageCnt,apstrHUriageData,false)

	case SQL_NG
		call csOutputLogTxt(err.number, "afGetHUriage(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf730")	
		call asDisplayMsg(SQL_NG)
		exit function
	case SQL_DATA_NONE
		Redim apstrHUriageData(2,0)
		apstrHUriageData(0,0) = 0
		apstrHUriageData(1,0) = 0
		apstrHUriageData(2,0) = 0
	end select
	
afGetHUriage = true

end function
%>

<%
function afDBKoushin()
'************************************************************************
'*  関数名　　: afDBKoushin() 
'*  版数　　　: 001
'*  機能概要　: DB更新処理
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/18 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
Dim xSql
Dim xIdx
Dim xSysDate
Dim xKyakusu    '客数
Dim xUKingaku   '売上金額
Dim xBumonCd    '部門CD
Dim xUBunruiCd  '売上分類CD

	afDBKoushin = false
	
	on error resume next
	
	xSysDate = cfSetDateTime()
	
	objConn.BeginTrans 'トランザクション開始
	
	'一旦Delete
	xSql = "Delete from A_日別売上分類F "
	xSql = xSql & " where 企業CD=" & aplngKigyoCd
	xSql = xSql & "   and 店舗CD=" & apintTenpoCd

	if apTBunruiFlg = "1" then
		xSql = xSql & "  and 部門CD = 0 "
	else
		if InStr(Request("selBumonList"),"NOSELECT") = 0 then	'選択無し以外
			xSql = xSql & "  and 部門CD in (" & Request("selBumonList") & ") "
		else
			xSql = xSql & "  and 部門CD <> 0 "
		end if 
	end if
	
	xSql = xSql & "  and 売上日='" & apstrUriageDate & "'"

	objConn.execute xSql
				
	if err<>0 then
		call csOutputLogTxt(err.number, "afDBKoushin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf730")
		asDisplayMsg(SQL_NG)
		objConn.RollbackTrans 'ロールバック
		exit function
	end if
	
	xKyakusu   = Split(Request("txtKyakusu"), ", ")
	xUKingaku  = Split(Request("txtUKingaku"), ", ")
	xBumonCd   = Split(Request("hidBumonCd"), ", ")
	xUBunruiCd = Split(Request("hidUBunruiCd"), ", ")
	
	'表示行数分Insert
	for xIdx = 0 to CCur(Request("hidRowCnt")) - 1
	
		if (xKyakusu(xIdx) <> "0" or xUKingaku(xIdx) <> "0") then

			xSql = "insert into A_日別売上分類F ("
			xSql = xSql & "企業CD,店舗CD,売上日,部門CD,売上分類CD,客数,金額,ﾕｰｻﾞID,更新日付"
			xSql = xSql & ") values ("
			xSql = xSql & aplngKigyoCd & "," & apintTenpoCd & ",'" & apstrUriageDate & "',"
			'店舗分類のみの場合、部門は"0"設定
			if apTBunruiFlg = "1" then
				xSql = xSql & "0,"
			else
				xSql = xSql & xBumonCd(xIdx) & ","
			end if
			xSql = xSql & xUBunruiCd(xIdx) & "," & xKyakusu(xIdx) & "," & xUKingaku(xIdx) & ","
			xSql = xSql & "'" & Session("LogonID") & "','" & xSysDate  & "')"
		
			objConn.execute xSql
					
			if err<>0 then
				call csOutputLogTxt(err.number, "afDBKoushin(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","taf730")
				asDisplayMsg(SQL_NG)
				objConn.RollbackTrans 'ロールバック
				exit function
			end if
			
		end if
		
	next
	
	objConn.CommitTrans 'コミット
	
	afDBKoushin = true

end function
%>

<%
sub asEditHtml()
'************************************************************************
'*  関数名　　: asEditHtml() 
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2008/06/17 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
Dim xIdx
Dim xBumonCd

%>

<body onload="afOnload();">
<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">	

	<table ALIGN="center" VALIGN="top" WIDTH="*" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
		<%
		xBumonCd = 0
		for xIdx = 0 to apintMstDataCnt - 1
			if (CStr(xBumonCd) <> CStr(apstrMstData(1,xIdx)) and CStr(apTBunruiFlg) = "0") then
		%>
			<tr>
				<td width="580px" align="left" bgcolor="<% = MASTER_TABLE_SUBFIELD %>" colspan="5" nowrap>
					<%=apstrMstData(1,xIdx)%></td>
			</tr>
		<%
			end if
		%>
			<tr>
				<td width="80px" align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap><%=apstrMstData(2,xIdx)%></td>
				<td width="280px" align="left" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><%=apstrMstData(3,xIdx)%></td>
				<td width="60px"  align="right" bgcolor="<% = SELL_TABLE_FIELD %>"nowrap>
					<input type=text onblur="afOnBlur(<%=xIdx%>,'Kyakusu');" onchange="" maxlength=7 style="width:60px;height:20px;text-align:right" name="txtKyakusu" value="<%=apstrMstData(4,xIdx)%>">
				</td>
				<td width="80px"  align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap>
					<input type=text onblur="afOnBlur(<%=xIdx%>,'UKingaku');" onchange="" maxlength=11 style="width:80px;height:20px;text-align:right" name="txtUKingaku" value="<%=apstrMstData(5,xIdx)%>">
				</td>
				<td width="80px"  align="right" bgcolor="<% = SELL_TABLE_FIELD %>" nowrap><label id="lblTanka"></label></td>
			</tr>
			<input type="hidden" name="hidBumonCd" value="<%=apstrMstData(0,xIdx)%>">
			<input type="hidden" name="hidUBunruiCd" value="<%=apstrMstData(2,xIdx)%>">
		<%
		xBumonCd = apstrMstData(1,xIdx)
		next%>
	</table>

	<!--hidden-->
	<input type="hidden" name="selTenpoList" value="<%=apintTenpoCd%>">
	<input type="hidden" name="selBumonList" value="<%=Request("selBumonList")%>">
	<input type="hidden" name="selUriageYear" value="<%=Request("selUriageYear")%>">
	<input type="hidden" name="selUriageMonth" value="<%=Request("selUriageMonth")%>">
	<input type="hidden" name="selUriageDay" value="<%=Request("selUriageDay")%>">
	<input type="hidden" name="hidRowCnt" value="<%= apintMstDataCnt %>">
	<input type="hidden" name="hidTBunruiFlg" value="<%= apTBunruiFlg %>">
	<input type="hidden" name="hidPhase">
</form>

<form action="midashi.asp" method="POST" name="frmMidashi" onsubmit="return false" target="fraMidashi">
	<input type="hidden" name="hidKyakusu" value="<%=apstrHUriageData(0,0)%>">
	<input type="hidden" name="hidUKingaku" value="<%=apstrHUriageData(1,0)%>">
	<input type="hidden" name="hidTanka" value="<%=apstrHUriageData(2,0)%>">
	<input type="hidden" name="hidRowCnt" value="<%= apintMstDataCnt %>">
</form>
<script language="javascript">
<!--
	parent.fraMeisai.frmMidashi.hidTanka.value = Math.round(parent.fraMeisai.frmMidashi.hidTanka.value);
	parent.fraMeisai.frmMidashi.submit();
-->
</script>
<noframes>
<body>
<p>このページにはフレームが使用されていますが、お使いのブラウザではサポートされていません。
</body>
</noframes>

<%
'************************************************************************
'**                            JavaScript							   **
'************************************************************************	
%>

<script Language="JavaScript">
<!--

//onload時の値セット
function afOnload(){
	var x0Flg = 0;

	if (document.frmMeisai.hidRowCnt.value==1){
		x0Flg = 1;
	}else{
		x0Flg = 0;
	}
		
	//2重クリック解除
	parent.fraCommand.afDisableOff();
		
	//フォーマット
	for (xIdx=0; xIdx< <%= apintMstDataCnt %>; xIdx++){
		if (x0Flg==0){
			frmMeisai.elements['txtKyakusu'][xIdx].value = cfChgNumToStr(frmMeisai.elements['txtKyakusu'][xIdx].value);	
			frmMeisai.elements['txtUKingaku'][xIdx].value = cfChgNumToStr(frmMeisai.elements['txtUKingaku'][xIdx].value);
		}else{
			frmMeisai.elements['txtKyakusu'].value = cfChgNumToStr(frmMeisai.elements['txtKyakusu'].value);	
			frmMeisai.elements['txtUKingaku'].value = cfChgNumToStr(frmMeisai.elements['txtUKingaku'].value);
		}
		//客単価設定
		afSetTanka(xIdx);
	}
	
}
	
//onblur時処理
function afOnBlur(vRowCnt,vStr){
	var x0Flg = 0;

	if (document.frmMeisai.hidRowCnt.value==1){
		x0Flg = 1;
	}else{
		x0Flg = 0;
	}
	
	//客単価とりあえず"0"設定
	if (x0Flg==0){
		lblTanka[vRowCnt].innerText = 0;
	}else{
		lblTanka.innerText = 0;
	}
	
	//入力があればチェック
	if (x0Flg==0){
		if (document.frmMeisai.elements['txt' + vStr][vRowCnt].value != ""){

			//入力チェック
			if (afChkText(vRowCnt,vStr)== false){return false;}
			
			//フォーマット
			frmMeisai.elements['txt' + vStr][vRowCnt].value = cfChgNumToStr(frmMeisai.elements['txt' + vStr][vRowCnt].value);
		}
	}else{
		if (document.frmMeisai.elements['txt' + vStr].value != ""){

			//入力チェック
			if (afChkText(vRowCnt,vStr)== false){return false;}
			
			//フォーマット
			frmMeisai.elements['txt' + vStr].value = cfChgNumToStr(frmMeisai.elements['txt' + vStr].value);
		}
	}
		
	//合計値をセット
	afSetSum(vRowCnt,vStr);
	
	//単価設定
	afSetTanka(vRowCnt);
	
	return true;
}
	
//入力チェック
function afChkText(vRowCnt,vStr){
	var xColumnNm;
	var xKeta;
	var x0Flg = 0;

	if (document.frmMeisai.hidRowCnt.value==1){
		x0Flg = 1;
	}else{
		x0Flg = 0;
	}
	
	if (vStr == "Kyakusu") {
		xColumnNm = "客数";
		xKeta = 6;
	}else{
		xColumnNm = "売上金額";
		xKeta = 9;
	}
	
	if (x0Flg==0){
		if (csFuncToHankaku(document.frmMeisai.elements['txt' + vStr][vRowCnt])==false){return false;}
		xWkData=frmMeisai.elements['txt' + vStr][vRowCnt].value;
		frmMeisai.elements['txt' + vStr][vRowCnt].value=cfChgStrToNum(frmMeisai.elements['txt' + vStr][vRowCnt].value);
		if (csFuncIsNumeric2(document.frmMeisai.elements['txt' + vStr][vRowCnt],xKeta,0)==false){
			frmMeisai.elements['txt' + vStr][vRowCnt].value=xWkData;
			return false;}
		if (frmMeisai.elements['txt' + vStr][vRowCnt].value<0){
			alert("０以上を入力して下さい");
			frmMeisai.elements['txt' + vStr][vRowCnt].focus();
			return false;}
	}else{
		if (csFuncToHankaku(document.frmMeisai.elements['txt' + vStr])==false){return false;}
		xWkData=frmMeisai.elements['txt' + vStr].value;
		frmMeisai.elements['txt' + vStr].value=cfChgStrToNum(frmMeisai.elements['txt' + vStr].value);
		if (csFuncIsNumeric2(document.frmMeisai.elements['txt' + vStr],xKeta,0)==false){
			frmMeisai.elements['txt' + vStr].value=xWkData;
			return false;}
		if (frmMeisai.elements['txt' + vStr].value<0){
			alert("０以上を入力して下さい");
			frmMeisai.elements['txt' + vStr].focus();
			return false;}
	}
		
	return true;
}

//客単価設定
function afSetTanka(vRowCnt){
	var xKyakusu;
	var xUKingaku;
	var x0Flg = 0;

	if (document.frmMeisai.hidRowCnt.value==1){
		x0Flg = 1;
	}else{
		x0Flg = 0;
	}
	
	if (x0Flg==0){
		xKyakusu = frmMeisai.elements['txtKyakusu'][vRowCnt].value;
		xUKingaku = frmMeisai.elements['txtUKingaku'][vRowCnt].value;
		if (xKyakusu == "" || xUKingaku == ""){
			lblTanka[vRowCnt].innerText = 0;
		}else{
			if (xKyakusu != 0 && xUKingaku != 0){ 
				lblTanka[vRowCnt].innerText = cfChgNumToStr(Math.round(cfChgStrToNum(xUKingaku)/cfChgStrToNum(xKyakusu)));
			}else{
				lblTanka[vRowCnt].innerText = 0;
			}
		}
	}else{
		xKyakusu = frmMeisai.elements['txtKyakusu'].value;
		xUKingaku = frmMeisai.elements['txtUKingaku'].value;
		if (xKyakusu == "" || xUKingaku == ""){
			lblTanka.innerText = 0;
		}else{
			if (xKyakusu != 0 && xUKingaku != 0){ 
				lblTanka.innerText = cfChgNumToStr(Math.round(cfChgStrToNum(xUKingaku)/cfChgStrToNum(xKyakusu)));
			}else{
				lblTanka.innerText = 0;
			}
		}
	}
}

//【見出し】売上分類合計(客数/売上金額)・客単価計算
function afSetSum(vRowCnt,vStr){
	var xIdx;
	var xSum;
	var xUriage;
	var xKyakusu;
	var xUKingaku;
	var x0Flg = 0;

	if (document.frmMeisai.hidRowCnt.value==1){
		x0Flg = 1;
	}else{
		x0Flg = 0;
	}

	//売上分類合計計算
	xSum = 0;
	for (xIdx=0; xIdx< <%= apintMstDataCnt %>; xIdx++){
		if (x0Flg==0){
			xUriage = document.frmMeisai.elements['txt' + vStr][xIdx].value;
		}else{
			xUriage = document.frmMeisai.elements['txt' + vStr].value;
		}
		if (xUriage != 0){
			xSum = xSum + cfChgStrToNum(xUriage);
		}
	}
	parent.fraMidashi['lbl' + vStr + 'Sum'].innerText = cfChgNumToStr(xSum);
	
	//客単価計算
	xKyakusu = cfChgStrToNum(parent.fraMidashi['lblKyakusuSum'].innerText);
	xUKingaku = cfChgStrToNum(parent.fraMidashi['lblUKingakuSum'].innerText);
	if (xKyakusu != 0 && xUKingaku != 0){ 
		parent.fraMidashi.lblMTanka.innerText = cfChgNumToStr(Math.round(xUKingaku/xKyakusu));
	}else{
		parent.fraMidashi.lblMTanka.innerText = 0;
	}
	
	return true;
}

//更新ボタン押下時処理
function afChkKoushin(){	
	var x0Flg = 0;

	if (document.frmMeisai.hidRowCnt.value==1){
		x0Flg = 1;
	}else{
		x0Flg = 0;
	}
	
	//入力ﾁｪｯｸ
	for (xIdx=0; xIdx< <%= apintMstDataCnt %>; xIdx++){
		if (x0Flg==0){
			//入力があればチェック
			if (document.frmMeisai.elements['txtKyakusu'][xIdx].value != ""){
				if (afChkText(xIdx,'Kyakusu')==false){return false;}
			}
			if (document.frmMeisai.elements['txtUKingaku'][xIdx].value != ""){
				if (afChkText(xIdx,'UKingaku')==false){return false;}
			}
			//客数が""設定の場合、一時的に0をセット
			if (document.frmMeisai.elements['txtKyakusu'][xIdx].value == ""){
				document.frmMeisai.elements['txtKyakusu'][xIdx].value = 0;
			}
			//売上金額が""設定の場合、一時的に0をセット
			if (document.frmMeisai.elements['txtUKingaku'][xIdx].value == ""){
				document.frmMeisai.elements['txtUKingaku'][xIdx].value = 0;
			}
		}else{
			//入力があればチェック
			if (document.frmMeisai.elements['txtKyakusu'].value != ""){
				if (afChkText(xIdx,'Kyakusu')==false){return false;}
			}
			if (document.frmMeisai.elements['txtUKingaku'].value != ""){
				if (afChkText(xIdx,'UKingaku')==false){return false;}
			}
			//客数が""設定の場合、一時的に0をセット
			if (document.frmMeisai.elements['txtKyakusu'].value == ""){
				document.frmMeisai.elements['txtKyakusu'].value = 0;
			}
			//売上金額が""設定の場合、一時的に0をセット
			if (document.frmMeisai.elements['txtUKingaku'].value == ""){
				document.frmMeisai.elements['txtUKingaku'].value = 0;
			}
		}
	}
	
	return true;
}

<% 
	'JavaScript関数呼び出し
	call csFuncIsBlank 
	call csFuncToHankaku
	call csFuncIsNumeric2

%>

//-->
</script>

<%
	'JavaScript関数呼び出し
	call cfFormatNumber

end sub
%>

<%
Sub asDisplayMsg(vMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: vMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/06/16 Rev 8.6.16 新規作成  by M.Iiduka
'************************************************************************
Dim xstrMsg
%>
<script Language="JavaScript">
<!--
	parent.fraMidashi.location.href="../null.asp";
//-->
</script>
<%
	select case cint(vMsgCd)	
	case 3
		xstrMsg = "売上分類マスタに必要なデータが存在しませんでした"
		
	case SQL_SUCCESS
		xstrMsg = "更新が終了しました"
		
	case SQL_DATA_NONE
		xstrMsg = "検索データはありませんでした"		
		
	case SQL_NG
		xstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">
	</head>
	<body onload="frmCommand.submit();">
		<form name="frmCommand" method="post" action="command.asp" target="fraCommand">
			<input type="hidden" name="hidPhase" value="0">
		</form>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=xstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
