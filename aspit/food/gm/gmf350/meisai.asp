<%@ Language=VBScript %>
<% Option Explicit %>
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
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2000/03/01 Ver 001 版数を001とする  by 中本
'*  　　　　　　　: 2007/03/13 rev 7.3.14 仕入先選択対応  by 山村
'*	　　　　　    : 2008/03/25 Rev 8.3.25 取扱終了日入力機能追加 by 大庭
'*	　　　　　    : Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


//ページボタン押下時の更新確認メッセージ
function afNextUpdateMsg(jFlg,jCnt)
{
	frmIchiran.hidKensakuHoukou.value=jFlg;
	if(frmIchiran.hidUpdPhase.value==1){
		if (confirm("編集されています、更新しますか？")){
			//更新して次のページへ
			if (afChkData(jCnt) == true){	//入力データチェック
				frmIchiran.hidUpFlg.value=1;
				frmIchiran.submit();
				return true;
			}else
				return false;}
		else{
			return false;}
	}
	frmIchiran.submit();
	return;

}

//更新ボタン押下時のメッセージ
function afUpdateMsg(apRecCnt)
{
	if (confirm("更新しますか？")==false){
		return false;
	}
	//更新して次のページへ
	if (afChkData(apRecCnt)==false){	//入力データチェック
		return false;
	}
	frmIchiran.hidUpFlg.value=2;
	frmIchiran.submit();		
	return true;
}

//入力データチェック
function afChkData(jCnt)
{
	var jIdx;
	if (jCnt==0){
	//一行のみの場合
		if(frmIchiran.chkSentaku.checked){
		
			//優先順位
			csFuncToHankaku(frmIchiran.txtYusenJuni);
			if(csFuncIsNumeric2(frmIchiran.txtYusenJuni,2,0)==false){return false}
		
			//取引終了日
			if ((frmIchiran.txtEndDateY.value == "" && frmIchiran.selEndDateM.value == "99" && frmIchiran.selEndDateD.value == "99")==false){
				csFuncToHankaku(frmIchiran.txtEndDateY);
				if(csFuncIsNumeric2(frmIchiran.txtEndDateY,4,0)==false){return false};
				if(frmIchiran.txtEndDateY.value < 1){
					alert("日付の設定が誤っています");
					frmIchiran.txtEndDateY.focus();
					return false;	
				}	
				if(csFuncChkDate(frmIchiran.txtEndDateY,frmIchiran.selEndDateM,frmIchiran.selEndDateD)==false){
					frmIchiran.txtEndDateY.focus();
					return false;
				}
			}
		}
	}else{
	//複数行の場合
		for(jIdx=0;jIdx<frmIchiran.chkSentaku.length;jIdx++){
			if(frmIchiran.chkSentaku[jIdx].checked){
				
				//優先順位
				csFuncToHankaku(frmIchiran.txtYusenJuni[jIdx]);
				if(csFuncIsNumeric2(frmIchiran.txtYusenJuni[jIdx],2,0)==false){return false}
				
				//取引終了日
				if ((frmIchiran.txtEndDateY[jIdx].value == "" && frmIchiran.selEndDateM[jIdx].value == "99" && frmIchiran.selEndDateD[jIdx].value == "99")==false){
					csFuncToHankaku(frmIchiran.txtEndDateY[jIdx]);
					if(csFuncIsNumeric2(frmIchiran.txtEndDateY[jIdx],4,0)==false){return false};
					if(frmIchiran.txtEndDateY[jIdx].value < 1){
						alert("日付の設定が誤っています");
						frmIchiran.txtEndDateY[jIdx].focus();
						return false;	
					}
					if(csFuncChkDate(frmIchiran.txtEndDateY[jIdx],frmIchiran.selEndDateM[jIdx],frmIchiran.selEndDateD[jIdx])==false){
						frmIchiran.txtEndDateY[jIdx].focus();
						return false;
					}
				}
			}
		}	
	}		
	//frmIchiran.hidUpFlg.value=1;
	//frmIchiran.submit();		
	return true;
}

//検索ボタン使用不可解除
function CommandRedrawOK()
{
    parent.fraCommand.imgKensaku.removeAttribute("disabled");
    parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
}

<%
	call csFuncIsNumeric2
	call csFuncToHankaku
	Call csFuncChkDate()
%>
//-->
</script>
</head>
<%

Dim apintRcdNum				'レコードナンバー
Dim agstrTblData()			'検索結果データ
Dim agblnResultFlg			'検索結果フラグ
	
Dim aplngKigyoCd			'引継企業CD
Dim aplngTenpoCd			'引継店舗CD
Dim aplngShiiresaki			'引継仕入先CD
Dim apintSetteiFlg			'設定基準
	
Dim aglngTotalData			'検索データ総数
Dim apintHyojiKensu			'明細部に表示件数
'Const CON_DEBUG="Debug"
Const CON_DEBUG=""

	'メイン
	call Main
	'DB接続解除
	call cfCloseDatabase
	
Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'DB接続
	if Not cfConnectDatabase then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(meisai.asp)" & err.Description, "Error","gmf350")
		exit sub
	end if
	
	'企業CD
	aplngKigyoCd = Session("Wk_ComCD")
	'表示件数				
	apintHyojiKensu = Request("selKensu")
	'店舗コード
	aplngTenpoCd = Request("selTenpoList")			
	'仕入先コード
	aplngShiiresaki = Request("selShiireList")			
	'検索開始レコード位置設定
	apintRcdNum = clng(Request("hidRcdNumber"))
	'設定基準
	apintSetteiFlg = Request("radSettei")
	
	select case Request("hidUpFlg")
	'前／次ページボタン押下時（更新あり）	
	case "1"
		'①データ更新
		if Not(afUpdate) then exit sub
		'②明細表示
		call asMeisaiHTML

	'更新ボタン押下時
	case "2"
		'①データ更新
		if Not(afUpdate) then exit sub
		'②更新終了のHTML表示
		call asErrorHTML(1)

	'初期表示、前／次ページボタン押下時（更新なし）	
	case else
		'明細表示
		call asMeisaiHTML	
	end select

End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/03/01 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2005/01/21 Ver 002 完全見直し  by 山村
'*  更新履歴　: 2007/03/13 Rev 3.7.14 仕入先選択対応  by 山村]
'*	更新履歴　: 2008/03/25 Rev 8.3.25 取扱終了日入力機能追加 by 大庭
'************************************************************************

	'SQL文作成
	if cint(apintSetteiFlg)=1 then
	'店舗指定
		xStr = "SELECT M_店舗仕入先選択.店舗CD"
		xStr = xStr & ",M_企業仕入先.仕入先CD"
		xStr = xStr & ",M_企業仕入先.仕入先略称"
		xStr = xStr & ",IsNull(M_店舗仕入先選択.優先順位,99)"
		xStr = xStr & ",IsNull(M_店舗仕入先選択.自動検品区分,0)"
		xStr = xStr & ",Isnull(M_店舗仕入先選択.取引終了日,'9999/99/99')"
		'FROM 
		xStr = xStr & " FROM (SELECT * FROM M_企業仕入先 WHERE 企業CD=" & aplngKigyoCd & ") M_企業仕入先"
		'JOIN
		xStr = xStr & " LEFT JOIN"
		xStr = xStr & "      (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & aplngKigyoCd & " AND 店舗CD = " & aplngTenpoCd & ") M_店舗仕入先選択"
		xStr = xStr & " ON  M_企業仕入先.企業CD=M_店舗仕入先選択.企業CD"
		xStr = xStr & " AND M_企業仕入先.仕入先CD=M_店舗仕入先選択.仕入先CD" 
		'ORDER
		xStr = xStr & " ORDER BY M_店舗仕入先選択.店舗CD DESC, M_店舗仕入先選択.優先順位, M_企業仕入先.仕入先CD"	
	else
	'仕入先指定
		xStr ="SELECT M_店舗仕入先選択.仕入先CD"
		xStr = xStr & ",M_店舗.店舗CD"
		xStr = xStr & ",M_店舗.店舗名称"
		xStr = xStr & ",IsNull(M_店舗仕入先選択.優先順位,99)"
		xStr = xStr & ",IsNull(M_店舗仕入先選択.自動検品区分,0)"
		xStr = xStr & ",Isnull(M_店舗仕入先選択.取引終了日,'9999/99/99')"
		'FROM 
		xStr = xStr & " FROM (SELECT * FROM M_店舗 WHERE 企業CD=" & aplngKigyoCd & ") M_店舗"
		'JOIN
		xStr = xStr & " LEFT JOIN"
		xStr = xStr & "      (SELECT * FROM M_店舗仕入先選択 WHERE 企業CD=" & aplngKigyoCd & " AND 仕入先CD = " & aplngShiiresaki & ") M_店舗仕入先選択"
		xStr = xStr & " ON  M_店舗.企業CD=M_店舗仕入先選択.企業CD"
		xStr = xStr & " AND M_店舗.店舗CD=M_店舗仕入先選択.店舗CD" 
		'ORDER
		xStr = xStr & " ORDER BY M_店舗仕入先選択.仕入先CD DESC, M_店舗.店舗CD"	
	end if
	'検索データの取得
	agblnResultFlg = cfMkSearchTbl(xStr,Request("hidKensakuHoukou"),apintHyojiKensu,apintRcdNum,aglngTotalData,agstrTblData,false)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		call asErrorHTML(SQL_NG)
		call csOutputLogTxt(err.number, "asMeisaiHTML(meisai.asp)" & ERR.DESCRIPTION, "Error","gmf350")
		exit sub
	case else
	'HTML文作成
		call asEditHTML
	end select	
	
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/03/01 Ver 001 版数を001とする  by 中本
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
Dim xButtonBack
Dim xButtonNext
Dim xIdx			'ｲﾝﾃﾞｯｸｽ
Dim xIdxS			'ｲﾝﾃﾞｯｸｽ
Dim xRow			'ｲﾝﾃﾞｯｸｽ
Dim xKbn(0,4)		'自動検品区分
Dim xSelect(4)	
Dim xCheck
Dim xYusen
Dim xPhaseHtml
Dim xFieldCd
Dim xFieldNm
Dim xDefY
Dim xDefM
Dim xDefD
		
	xKbn(0,0)="しない"
	xKbn(0,1)="委任"
	xKbn(0,2)="初回のみ"
	xKbn(0,3)="発注分のみ"
	xKbn(0,4)="変更無分のみ"

	'改ページボタン表示判別
	select case agblnResultFlg
	case BUTTON_NONE
	'ボタン無し
		xButtonBack="&nbsp;"
		xButtonNext="&nbsp;"
	case BUTTON_NEXT
	'次へボタン
		xButtonBack="&nbsp;"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(agstrTblData,2)+1 & ");'>"
	case BUTTON_BACK
	'前へボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(agstrTblData,2)+1 & ");'>"
		xButtonNext="&nbsp;"
	case BUTTON_BOTH
	'両ボタン
		xButtonBack="<input type='button' value='前のデータ' name='btnBack' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(2," & ubound(agstrTblData,2)+1 & ");'>"
		xButtonNext="<input type='button' value='次のデータ' name='btnNext' style='HEIGHT: 23px; WIDTH: 80px' onclick='afNextUpdateMsg(1," & ubound(agstrTblData,2)+1 & ");'>"
	end select

	if cint(apintSetteiFlg)=1 then
		xFieldCd="仕入先コード"
		xFieldNm="仕入先名称"
	else
		xFieldCd="店舗コード"
		xFieldNm="店舗名称"
	end if
'HTML作成
%>
<script language="JavaScript">
<!--

function MovePage(xNum)
{
	frmIchiran.hidRcdNumber.value=<% = apintHyojiKensu%> * (xNum - 2);
	if(afNextUpdateMsg(1, <%=ubound(agstrTblData,2)+1%>)==false){
		frmIchiran.selPage.value=frmIchiran.hidOldKensu.value;
	}
	//frmIchiran.hidKensakuHoukou.value=1;
	//frmIchiran.submit();
}

var popHelp;
function ajPop()
{
	asWindowChk();
	
	var url
	var option
	url = 'pop.asp'

	option = 'width=680,height=180,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	popHelp = window.open(url,'Help',option)

}

//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (popHelp==null){
		return true;	}
	if (popHelp.closed){
		return true;
	}else{
		popHelp.close();}
}

//-->
</script>

<body onunload="asWindowChk();CommandRedrawOK();"onload="frmIchiran.hidOldKensu.value=frmIchiran.selPage.value;">
	<form action="meisai.asp" method="post" name="frmIchiran" target="fraMeisai" onsubmit="return false">
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
	<tr height="21px">
		<td width="190px" align="right" nowrap>
			<INPUT type="hidden" name="selTenpoList" value="<% = aplngTenpoCd %>">
			<INPUT type="hidden" name="selShiireList" value="<% = aplngShiiresaki %>">
			<INPUT type="hidden" name="radSettei" value="<% = apintSetteiFlg %>">
			<INPUT type="hidden" name="hidUpFlg" value="0">
			<INPUT type="hidden" name="selKensu" value="<% = apintHyojiKensu %>">			
			<INPUT type="hidden" name="hidKensakuHoukou">									
			<INPUT type="hidden" name="hidRcdNumber" value="<%= apintRcdNum %>">
			<INPUT type="hidden" name="hidUpdPhase" value="0"></td>
		<td width="430px" align="center">
			<table align="center" border="0" cellPadding="0" cellSpacing="0" width="100%">
			<tr height="21px">
				<td NOWRAP align="right" width="80px"><%=xButtonBack%></td>
				<td NOWRAP width="260px">
				<table align="center" border="1" cellPadding="1" cellSpacing="1" width="100%">
				<tr height="21px">
					<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" align="center" width="100%" border="1">
					<font color="white">件数：</font>
					<font color="white"><strong><% = aglngTotalData %></strong></font>
					<font color="white">件（</font>
					<select name="selPage" style="WIDTH: 45px" onchange="MovePage(frmIchiran.selPage.value,<%=ubound(agstrTblData,2)+1%>);">
				<%for xIdx=1 to (clng(aglngTotalData)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu)
					if xIdx = clng(apintRcdNum)/clng(apintHyojiKensu)+1 then
						%><option value="<%=xIdx%>" selected><%=xIdx%></option><%
					else
						%><option value="<%=xIdx%>"><%=xIdx%></option><%
					end if
				next%></select>
					<font color="white"> / <% = (clng(aglngTotalData)+clng(apintHyojiKensu)-1)\clng(apintHyojiKensu) %>ページ）
					</font></td></tr></table></td>
					<input type="hidden" name="hidOldKensu">
				<td NOWRAP align="left" width="80px"><%=xButtonNext%></td></tr>
			</table></td>
		<td width="190px" align="right" nowrap>
			<input type="button" value="更新" style="HEIGHT: 23px;width:60px" onclick="afUpdateMsg(<%=ubound(agstrTblData,2)%>);">
		</td></tr>
	</table>
		
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" 
	 bgcolor="<% = MASTER_TABLE_FIELD %>" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>">
		<td noWrap width="100px" ALIGN="center"><font color="white"><%=xFieldCd%></font></td>
		<td noWrap width="250px" ALIGN="center"><font color="white"><%=xFieldNm%></font></td>
		<td noWrap width="60px"  ALIGN="center"><font color="white">選択</font></td>
		<td noWrap width="70px"  ALIGN="center"><font color="white">優先順位</font></td>
		<td noWrap width="100px" ALIGN="center"><font color="white">自動検品区分</font></td>
		<td noWrap width="200px" ALIGN="center"><font color="white">取引終了日</font></td>		
	</tr>
<%	'件数分Loop
	for xIdx = 0 to ubound(agstrTblData,2)
	
		'条件設定
		if  ubound(agstrTblData,2)=0 then 
			xPhaseHtml=""
		else
			xPhaseHtml="[" & xIdx & "]"
		end if
	
		'自動検品区分
		Erase xSelect
		xSelect(cint(agstrTblData(4,xIdx)))="Selected"
	
		'選択有無
		if IsNull(agstrTblData(0,xIdx)) then 
			xCheck=""
		else
			xCheck="checked"
		end if
	
		'優先順位
		if agstrTblData(3,xIdx) = "99" or IsNull(agstrTblData(3,xIdx)) then
			xYusen=""
		else
			xYusen=agstrTblData(3,xIdx)
		end if
		
		'取引終了日
		if agstrTblData(5,xIdx) = "9999/99/99" then
			xDefY = ""
			xDefM = "99"
			xDefD = "99"
		else
			xDefY = left(agstrTblData(5,xIdx),4)
			xDefM = mid(agstrTblData(5,xIdx),6,2)
			xDefD = mid(agstrTblData(5,xIdx),9,2)
		end if
%>
	<tr height="25px" bgcolor=<% = MASTER_TABLE_FIELD %>>
	<!--店舗CD/仕入先CD-->	
		<td noWrap ALIGN="right">
			<% = agstrTblData(1,xIdx) %>
			<INPUT type="hidden" name="hidKeyCd" value=<%= agstrTblData(1,xIdx) %>>
		</td>
	<!--店舗名/仕入先名-->	
		<td noWrap ALIGN="left">
			<% = cfSetSpace(agstrTblData(2,xIdx)) %>
		</td>
	<!--選択チェックボックス-->	
		<td noWrap ALIGN="center">
			<INPUT type="checkbox" name="chkSentaku" value="<% = agstrTblData(1,xIdx) %>" <%=xCheck%> 
			 onclick="frmIchiran.hidUpdPhase.value=1;if (this.checked){frmIchiran.hidSentaku<%=xPhaseHtml%>.value='on'}else{frmIchiran.hidSentaku<%=xPhaseHtml%>.value=''}">
			<INPUT type="hidden" name="hidSentaku" value="<% = xCheck %>">
		</td>
	<!--優先順位-->	
		<td noWrap ALIGN="center">
			<INPUT name="txtYusenJuni" style="text-align:right" style="WIDTH: 100%" maxlength="2" value="<%= xYusen %>" onchange="frmIchiran.hidUpdPhase.value=1;">
		</td>
	<!--自動検品区分-->	
		<td noWrap ALIGN="left">
			<select name="selKenpinKbn" style="width:100%" onchange="frmIchiran.hidUpdPhase.value=1;">
<%		for xRow=0 to 4	%>
				<option value="<%=xRow%>" <%=xSelect(xRow)%>><%=xKbn(0,xRow)%></option>
<%		next			%>
			</select>
		</td>
	<!--取引終了日-->		
		<td noWrap ALIGN="center">
			<INPUT name="txtEndDateY" style="text-align:right" style="WIDTH: 50px" maxlength="4" value="<%= xDefY %>" onchange="frmIchiran.hidUpdPhase.value=1;">年
			<select name="selEndDateM" style="width:45px" onchange="frmIchiran.hidUpdPhase.value=1;">
			<option value="99" selected></option>
<%		for xRow = 1 to 12
			if xRow = cint(xDefM) then  %>
				<option value="<%=xRow%>" selected><%=xRow%></option>
<%			else			%>
				<option value="<%=xRow%>"><%=xRow%></option>
<%			end if			
		next			%>
			</select>月
			<select name="selEndDateD" style="width:45px" onchange="frmIchiran.hidUpdPhase.value=1;">
			<option value="99" selected></option>
<%		for xRow=1 to 31
			if xRow = cint(xDefD) then  %>
				<option value="<%=xRow%>" selected><%=xRow%></option>
<%			else			%>
				<option value="<%=xRow%>"><%=xRow%></option>
<%			end if
		next			%>
			</select>日		
		</td>
	</tr>
<%	
	next
%>
	</table>
	<table WIDTH="770px" ALIGN="center" BORDER="0" CELLSPACING="1" CELLPADDING="2">
		<tr><td align="left">
			<font color="red"><a href='javascript:ajPop();'>自動検品区分の詳細はここをクリックすると確認できます</a></font>
		</tr></td>
	</table>
	</form>
	</body>
	</html>

<%
end sub
%>

<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2000/03/01 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2005/01/21 Ver 002 完全見直し  by 山村
'************************************************************************
Dim xUpdSiire		'仕入先
Dim xUpdCheck		'更新対象ﾁｪｯｸ
Dim xYusenJuni		'優先順位
Dim xKenpinKbn		'自動検品区分
Dim xEndDateY		'取引終了日(年)
Dim xEndDateM		'取引終了日(月)
Dim xEndDateD		'取引終了日(日)

Dim xIdx			'Index
Dim xTemp
Dim xSysDate
Dim xSql
Dim xCnt
Dim xLineCnt
Dim xErr
Dim xErrDescription

Dim xValUpdKeyCd	'仕入先or店舗
Dim xValUpdCheck	'更新対象ﾁｪｯｸ
Dim xValYusenJuni	'優先順位
Dim xValKenpinKbn	'自動検品区分
Dim xValEndDate 	'取引終了日

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	afUpdate=false
	
	'DB接続
'	if Not cfConnectDatabase then exit function
	
	xSysDate=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")

	xUpdSiire = Split(Request("hidKeyCd"),",")
	xUpdCheck = Split(Request("hidSentaku"),",")
	xYusenJuni = Split(Request("txtYusenJuni"),",")
	xKenpinKbn = Split(Request("selKenpinKbn"),",")
	xEndDateY = Split(Request("txtEndDateY"),",")
	xEndDateM = Split(Request("selEndDateM"),",")
	xEndDateD = Split(Request("selEndDateD"),",")	
	
	objConn.BeginTrans
	xLineCnt=ubound(xUpdSiire)
	for xIdx=0 to xLineCnt
	
		if cint(xLineCnt)=0 then
			xValUpdKeyCd=Trim(Request("hidKeyCd"))
			xValUpdCheck=Trim(Request("hidSentaku"))
			xValYusenJuni=Trim(Request("txtYusenJuni"))
			xValKenpinKbn=Trim(Request("selKenpinKbn"))
			if trim(Request("txtEndDateY")) = "" then
				xValEndDate = "9999"& "/" & right("0" & Request("selEndDateM"),2) & "/" & right("0" & Request("selEndDateD"),2) 
			else
				xValEndDate = right("000" & Request("txtEndDateY"),4) & "/" & right("0" & Request("selEndDateM"),2) & "/" & right("0" & Request("selEndDateD"),2) 
			end if			
		else
			xValUpdKeyCd=Trim(xUpdSiire(xIdx))
			xValUpdCheck=Trim(xUpdCheck(xIdx))
			xValYusenJuni=Trim(xYusenJuni(xIdx))
			xValKenpinKbn=Trim(xKenpinKbn(xIdx))
			if trim(xEndDateY(xIdx)) = "" then
				xEndDateY(xIdx) = "9999"
			end if
			xValEndDate =right("000" & Trim(xEndDateY(xIdx)),4)  & "/" & right("0" & Trim(xEndDateM(xIdx)),2) & "/" & right("0" & Trim(xEndDateD(xIdx)),2) 
		end if
		
		if xValYusenJuni="" or xValYusenJuni="0" then
			xValYusenJuni="99"
		end if
		if xValUpdCheck<>"" then
		'登録.更新
		
			xCnt=0
			
			xSql = "UPDATE M_店舗仕入先選択 SET"
			xSql = xSql & " 優先順位=" & xValYusenJuni
			xSql = xSql & ",自動検品区分=" & xValKenpinKbn
			xSql = xSql & ",取引終了日='" & xValEndDate & "'"
			xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
			xSql = xSql & ",更新日付='" & xSysDate & "'"
			xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
			if cint(apintSetteiFlg)=1 then
				xSql = xSql & " AND 店舗CD=" & aplngTenpoCd
				xSql = xSql & " AND 仕入先CD=" & xValUpdKeyCd
			else
				xSql = xSql & " AND 店舗CD=" & xValUpdKeyCd
				xSql = xSql & " AND 仕入先CD=" & aplngShiiresaki
			end if
			objConn.execute xSql,xCnt
			if err<>0 then
				xErr=err.number
				xErrDescription=ERR.DESCRIPTION
				call csOutputLogTxt(xErr, "afUpdate(meisai.asp)" &xErrDescription, "Error","gmf350")
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xSql,0,xErr,xErrDescription,FALSE)
				objConn.RollbackTrans
				call asErrorHTML(SQL_NG)
				exit function
			end if
			
			if cint(xCnt)<>0 then
				Call csInsLog(0,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			
			else
			'データ無し時→登録
				xSql = " INSERT INTO M_店舗仕入先選択 ("
				xSql = xSql & " 企業CD,店舗CD,仕入先CD,優先順位,自動検品区分,取引終了日,ﾕｰｻﾞID,更新日付)"
				xSql = xSql & " VALUES "
				xSql = xSql & "(" & aplngKigyoCd 
				if cint(apintSetteiFlg)=1 then
					xSql = xSql & "," & aplngTenpoCd & "," & xValUpdKeyCd
				else
					xSql = xSql & "," & xValUpdKeyCd & "," & aplngShiiresaki
				end if
				xSql = xSql & "," & xValYusenJuni
				xSql = xSql & "," & xValKenpinKbn
				xSql = xSql & ",'" & xValEndDate & "'"
				xSql = xSql & ",'" & Session("LogonID") & "'"
				xSql = xSql & ",'" & xSysDate & "')"
				objConn.execute xSql,xCnt
				if err<>0 then
					xErr=err.number
					xErrDescription=ERR.DESCRIPTION
					call csOutputLogTxt(xErr, "afUpdate(meisai.asp)" &xErrDescription, "Error","gmf350")
					'ｴﾗｰﾛｸﾞ
					Call csInsLog(0,xSql,0,xErr,xErrDescription,FALSE)
					objConn.RollbackTrans
					call asErrorHTML(SQL_NG)
					exit function
				else
					Call csInsLog(0,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
			end if	
		else
		'削除
			xSql = " DELETE FROM M_店舗仕入先選択"
			xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd 
			if cint(apintSetteiFlg)=1 then
				xSql = xSql & " AND 店舗CD=" & aplngTenpoCd
				xSql = xSql & " AND 仕入先CD=" & xValUpdKeyCd
			else
				xSql = xSql & " AND 店舗CD=" & xValUpdKeyCd
				xSql = xSql & " AND 仕入先CD=" & aplngShiiresaki
			end if
			objConn.execute xSql,xCnt
			if err<>0 then
				xErr=err.number
				xErrDescription=ERR.DESCRIPTION
				call csOutputLogTxt(xErr, "afUpdate(meisai.asp)" &xErrDescription, "Error","gmf350")
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xSql,0,xErr,xErrDescription,FALSE)
				call asErrorHTML(SQL_NG)
				exit function
			else
				Call csInsLog(0,xSql,xCnt,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if	
		end if
	next
	
	objConn.CommitTrans

	'DB接続解除
'	call cfCloseDatabase

	afUpdate=true
	
end function
%>


<%
Sub asErrorHTML(pNum)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pNum エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/12/21 Ver 001 版数を001とする  by 中本
'*  　　　　　: 2005/01/21 Ver 002 完全見直し  by 山村
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
Dim xMsg		'エラーメッセージ

	'HTML作成
	select case pNum
	case 1
		xMsg = "正常に更新しました"
	case SQL_DATA_NONE 
		if cint(apintSetteiFlg)=1 then
			xMsg = "企業仕入先マスタにデータがありませんでした"
		else
			xMsg = "店舗マスタにデータがありませんでした"
		end if
	case else
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
<script language="javascript">
<!--
    CommandRedrawOK();
//-->
</script>
<body> 
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong><%=xMsg%><strong></font></td></tr>
	</table>

</body>
</html>
<%
end sub
%>