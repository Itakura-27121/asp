<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : ???a?`?[?I???×?a?E?d?i?￢
'*  備考        :
'*  更新履歴    : 2000/12/01 Ver 001 版数を001とする  by 志藤
'*              : 2001/04/17 Ver 002 METAA，T?I?E?u?I?X?@by 林田
'*              : 2001/04/26 Ver 003 ?d???E?X?U?d?C?A ?@by 志藤
'*              : 2005/04/25 Ver 004 科目対応  by toho大森
'*              : 2005/10/18 Rev 5.10.19 客注対応 by 安倍
'*              : 2010/04/06 Rev 10.4.6 SVF化対応 by 田坂
'*              : 2011/02/10 Rev 11.2.10 納品明細書レイアウト変更対応 by M.Iiduka
'*              : 2013/11/15 Rev 13.11.15 配送ﾊﾟﾀｰﾝ追加対応 by 酒匂
'*              : 2014/10/17 Rev 14.10.17 件数部押下処理の修正 by 末永
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="koshin.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgHakko.removeAttribute("disabled");
	parent.fraCommand.imgHakko.src="../images/Hakko.gif";
	parent.fraCommand.imgSaihakko.removeAttribute("disabled");
	parent.fraCommand.imgSaihakko.src="../images/saihakko.gif";}

var Win;
//Windowを閉じる 
function asWindowChk()
{
	if (Win==null){
		return true;
	}
	if (Win.closed){
		return true;
	}else{
		Win.close();
	}
}
//出力用aspをオープンする
function asOpenRpt(){	
	//RptWinは第3ｳｲﾝﾄﾞｳの名前
	Win = window.open("","RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	afPreview();
	ajDisable(false);
}

function afBackNext()
{
	document.frmMeisai.action='meisai.asp';
	document.frmMeisai.target = 'fraMeisai';
	frmMeisai.submit();
}

//-->
</script>
<%
	call csGetCookie
%>

</head>

<%

Dim agintRcdNum			'レコードナンバー
Dim aglngTotalData		'検索データ総数
Dim agstrTblData()		'検索結果データ
Dim agblnResultFlg		'検索結果フラグ
Dim agintHyoujiKensu	'検索結果の1ページ表示件数
Dim agintKensakuHoukou	'検索方向
	
Dim aglngKigyoCd		'企業CD
Dim aglngTenpoCd		'店舗CD
Dim aglngBumonCd		'部門CD

Dim aglngKamokuCd		'科目CD
Dim aglngHaisouPaternCd	'配送ﾊﾟﾀｰﾝCD
Dim aglngKanriNumber	'管理番号

Dim agstrNohinF			'納品日FROM
Dim agstrNohinT			'納品日TO
Dim aglngShutsuKbn		'出力区分
Dim agintHakkoKbn       '発行区分
Dim agstrWKDate			'WKファイル作成日付・時刻

Dim agintNendoFlg		'年度ﾌﾗｸﾞ
Dim agintGetudoFlg		'月度ﾌﾗｸﾞ
Dim agstrKessanD		'決算日
Dim agstrKessanM		'決算月

Dim agstrDate_F			'対象期間FROM
Dim agstrDate_T			'対象期間TO

Dim agintTankaKbn       '単価計算区分
Dim agstrSimeYM			'締め年月

Dim agintAllCnt         'ﾁｪｯｸ全件数
Dim agintPageCnt        'ﾁｪｯｸ件数
Dim apstrSysDate		'ｼｽﾃﾑ日付

Dim agintPage			'改ページ区分 【なし：0  店舗毎：1 管理番号毎:2】
Dim agintSuryo			'数量区分 【数量0件を含む:0  数量0件を含まない:1】

	
	'メイン
	call Main

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
'*            : 2005/10/19 Rev 5.10.19 客注対応 by 安倍
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'変数にセット
	call asDataSet

	'システム日付取得(yyyy/mm/dd)
	apstrSysDate = cfSetDatetime()

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(true,apstrSysDate)
	end if
	
	'WKファイル登録・更新処理
	if Request("hidPhase") <> "" then
		if afWkNohinsyoKosin(agstrWKDate,aglngKigyoCd,1,aglngKanriNumber) = false then
			exit sub
		end if
	end if

'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	call afGetData
	
end sub
%>

<%
Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  版数　　　: 001
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/01/23 Ver 001 版数を001とする  by 高松
'*  　　　　　: 2005/04/25 Ver 002 科目対応  by toho大森
'*            : 2005/10/18 Rev 5.10.19 客注対応 by 安倍
'*            : 2013/11/15 Rev 13.11.15 配送ﾊﾟﾀｰﾝ追加対応 by 酒匂
'************************************************************************
	'変数にセット
	
	'企業コード
	aglngKigyoCd = Request("hidKigyoCd")	
				
	'納品日FROM
	agstrNohinF = Request("TaisyoFrom_Year") & "/" & right("00" & Request("TaisyoFrom_Month"),2) & "/" & right("00" & Request("TaisyoFrom_Day"),2)
	'納品日TO
	agstrNohinT = Request("TaisyoTo_Year") & "/" & right("00" & Request("TaisyoTo_Month"),2) & "/" & right("00" & Request("TaisyoTo_Day"),2)
	
	'店舗コード
	aglngTenpoCd = Request("selTenpo")
	
	'部門CD
	aglngBumonCd  = Request("selBumon")
	
	'科目CD
	aglngKamokuCd  = Request("selKamoku")
	
	'管理番号
	aglngKanriNumber = cfSetZero(Request("txtKanriNumber"))
	
	'配送ﾊﾟﾀｰﾝCD
	aglngHaisouPaternCd  = Request("selHaisouPatern")

	'出力区分	
	aglngShutsuKbn = Request("selKbn")				

	'改ページ区分 【なし：0  店舗毎：1 管理番号毎:2】
	agintPage = Request("radPage")
	'数量区分 【数量0件を含む:0  数量0件を含まない:1】
	agintSuryo = Request("radSuryo")

	
	'表示件数
	if Request("hidHyoujiKensu") <> "" then
		agintHyoujiKensu = Request("hidHyoujiKensu")
	else
		agintHyoujiKensu = 10
	end if

	'検索方向
	if Request("hidKensakuHoukou") = ""  then
		agintKensakuHoukou = 0
	else
		agintKensakuHoukou = Request("hidKensakuHoukou")
	end if

	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	
	'WKファイル作成日付・時刻
	agstrWKDate = Request("hidWKDate")
	
	'発行区分
	agintHakkoKbn = 1

	'決算日
	agstrKessanD = Request("hidKessanD")
	'決算月
	agstrKessanM = Request("hidKessanM")
	'年度ﾌﾗｸﾞ
	agintNendoFlg = Request("hidNendoFlg")
	'月度ﾌﾗｸﾞ
	agintGetudoFlg = Request("hidGetudoFlg")
	
	'締め年月
	agstrSimeYM = Request("hidSimeYM")
	
	'単価計算区分
	agintTankaKbn = Request("hidTankaKbn")
	
	'締め年月対象期間From・To
	if agstrSimeYM = "" then
		agstrDate_F = "0000/00/00"
		agstrDate_T = "0000/00/00"
	else
		call csGetGetudoDate(agstrSimeYM,right("00" & agstrKessanD,2),agintGetudoFlg,agstrDate_F,agstrDate_T)
	end if
	
	'ﾁｪｯｸ全件数
	if Request("hidAllCnt") = ""  then
		agintAllCnt = 0
	else
		agintAllCnt = Request("hidAllCnt")
	end if
	
	'ﾁｪｯｸ件数
	agintPageCnt = 0

End sub
%>

<%
sub afGetData()
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: SVG_納品明細書よりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2002/02/12 Ver 001 版数を001とする  by 高松
'*  　　　　　: 2005/04/25 Ver 002 科目対応  by toho大森
'*  　　　　　: 2005/10/18 Rev 5.10.19 客注対応 by 安倍
'*  　　　　　: 2010/04/06 Rev 10.4.6 SVF化対応 by 田坂
'*            : 2013/11/15 Rev 13.11.15 配送ﾊﾟﾀｰﾝ追加対応 by 酒匂
'************************************************************************
	Dim apstrSQL          'ＳＱＬ文
	
	if Request("hidPhase") = "" then
		'WKファイル作成日付取得(yyyy/mm/dd hh:mm:ss)
		agstrWKDate=cfSetDatetime()
	
		'WKファイル作成
		if afWkNohinsyoData(agstrWKDate,aglngKigyoCd,aglngTenpoCd,_
							aglngBumonCd,aglngKamokuCd,aglngKanriNumber,aglngHaisouPaternCd,_
							agstrNohinF,agstrNohinT,_
							aglngShutsuKbn,agintHakkoKbn,1) = false then
			exit sub
		end if
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'WKファイル読込
	apstrSQL = ""
	apstrSQL = apstrSQL & "SELECT 選択,納品日,店舗CD,店舗名称,"
	apstrSQL = apstrSQL & "       部門CD,部門名称,SUM(金額) AS 金額,"
	'科目追加
	apstrSQL = apstrSQL & "       科目CD,科目名称 "
	apstrSQL = apstrSQL & "       ,管理番号 "
	apstrSQL = apstrSQL & "       ,配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称 "
	apstrSQL = apstrSQL & "FROM  SVG_納品明細書 "
	apstrSQL = apstrSQL & "WHERE 企業CD = " & aglngKigyoCd & " AND " 
	apstrSQL = apstrSQL & "      SESSIONID = '" & SESSION.SessionID & "' AND " 
	apstrSQL = apstrSQL & "      作成日時 = '" & agstrWKDate & "' " 
	If CStr(aglngKanriNumber) = "0" Then
		apstrSQL = apstrSQL & " AND 管理番号 >= 0 "
	Else
		apstrSQL = apstrSQL & " AND 管理番号 = " & aglngKanriNumber
	End If
	apstrSQL = apstrSQL & "GROUP BY 選択,納品日,店舗CD,店舗名称,部門CD,部門名称, "
	'科目追加
	apstrSQL = apstrSQL & "       科目CD,科目名称 "
	apstrSQL = apstrSQL & "       ,管理番号 "
	apstrSQL = apstrSQL & "       ,配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称 "
	apstrSQL = apstrSQL & "ORDER BY 納品日,店舗CD,部門CD "
	apstrSQL = apstrSQL & ",管理番号 "
	apstrSQL = apstrSQL & ",配送ﾊﾟﾀｰﾝCD "
	
	'検索結果を配列に格納
	agblnResultFlg = cfMkSearchTbl(apstrSQL,agintKensakuHoukou,Cint(agintHyoujiKensu),agintRcdNum,aglngTotalData,agstrTblData,True)

	'戻り値
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_DATA(SQL_DATA_NONE)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetData(meisai.asp):" & err.Description & "【SQL】:" & apstrSQL, "Error", "ggr040")
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	case else
	'HTML文作成
		call asEditHTML
	end select	
	
	'操作監視履歴(検索終了)
	if PG_KANSHI="ON" then
		call cfSrchWriteEndLog(true,apstrSysDate)
	end if
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名      : Sub asEditHTML() 
'*  機能概要    : 明細表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2002/02/12 Ver 001 版数を001とする  by 高松
'*              : 2013/11/15 Rev 13.11.15 配送ﾊﾟﾀｰﾝ追加対応 by 酒匂
'*              : 2014/10/17 Rev 14.10.17 件数部押下処理の修正 by 末永
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
'************************************************************************
Dim apintIdx
Dim apintCnt

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	'HTML作成
%>
	<script language="JavaScript">
<!--
	
	//選択にﾃﾞｰﾀｾｯﾄ
	function afSetSentaku(){
		var xCnt;
		var xPageCnt;
		
		xPageCnt = <%=agintPageCnt%>;
		xCnt = 0
		if (frmMeisai.chkSentaku.length == null) {
			if (frmMeisai.chkSentaku.checked == true) {
				frmMeisai.hidSentaku.value = '1';
				xCnt = eval(xCnt) + 1;
			}else{
				frmMeisai.hidSentaku.value = '0';
			}
		}else{
			for (var i = 0;i<=<%=ubound(agstrTblData,2)%>;i++){
				if (frmMeisai.chkSentaku[i].checked == true){
					frmMeisai.hidSentaku[i].value = '1';
					xCnt = eval(xCnt) + 1;
				}else{
					frmMeisai.hidSentaku[i].value = '0';
				}
			}		
		}
		
		if (eval(xCnt) != eval(xPageCnt)){
			frmMeisai.hidAllCnt.value = eval(frmMeisai.hidOutCnt.value) + eval(xCnt) - eval(xPageCnt);
		}else{
			frmMeisai.hidAllCnt.value = eval(frmMeisai.hidOutCnt.value) + eval(xCnt)
		}
	}
	
	function afChkSentaku(){
		if (frmMeisai.hidAllCnt.value == 0){
			alert("出力明細が選択されていません");
			ajDisable(false);
			return false;
		}
		return true;
	}
	//-->
	</script>
	
	<body onload="ajPrevOn();" onUnload="asWindowChk();">


	<center>
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<!--ボタン・件数部-->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="770">
		<tr>
			<td width="20%" align="center">
				<table BORDER="0" CELLSPACING="1" CELLPADDING="1">
					<tr>
					<td>
						<INPUT type="button" value="全選択" name="btnAllSelect" style="WIDTH: 75px" width="75" onclick="csChkChgVal(true);">
					</td>
					<td>
						<INPUT type="button" value="選択解除" name="btnBreakSelect" style="WIDTH: 75px" width="75" onclick="csChkChgVal(false);">
					</td>
					
					<%'ページ判定処理%>
					<%select case agblnResultFlg%>
	
					<%'初回検索時,残りデータ無しの処理%>
					<%case BUTTON_NONE%>	
						<TD width=25%>　
							<LABEL style="WIDTH: 75px" width=75>
							</LABEL>			
						</TD>
								
					<%'最後のページのときの処理%>
					<%case BUTTON_BACK%>
						<TD  width=25% align=right>　
							<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
							onclick="frmMeisai.hidKensakuHoukou.value=2;ajDisable(true);afSetSentaku();afBackNext();">

						</TD>

					<%'途中のページのときの処理%>
					<%case BUTTON_BOTH%>
						<TD  width=25% align=right>　
							<INPUT type="button" value="前のデータ" name=btnBefore style="WIDTH: 75px" width=75 
							onclick="frmMeisai.hidKensakuHoukou.value=2;ajDisable(true);afSetSentaku();afBackNext();">

						</TD>

					<%'最初のページのときの処理%>
					<%case BUTTON_NEXT%>
						<TD width=25% align=right>　
							<LABEL style="WIDTH: 75px" width=75>
							</LABEL>
						</TD>
							
					<%end select%>

					<TD width=50% align=center>
						<TABLE width=200 BORDER="1" CELLSPACING="0" CELLPADDING="0"
							   bordercolor		=<% = GG_TABLE_BORDERCOLOR %> 
							   bordercolordark	=<% = GG_TABLE_BORDERCOLORDARK %> 
							   bordercolorlight	=<% = GG_TABLE_BORDERCOLORLIGHT %>>
								<TR>		
								<TD NOWRAP ALIGN="center" bgcolor=<% = GG_TABLE_TITLE %> height=21px>
									<FONT color=white>件数：</FONT>
									<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
									<FONT color=white>件</font>
									<select name="selPage" onChange="afSetSentaku();afMovePage(<%=agintHyoujiKensu%>,this.value);">
								<%	For apintIdx = 1 To CLng((CLng(aglngTotalData) + agintHyoujiKensu - 1) \ agintHyoujiKensu) 
										If apintIdx = CLng(agintRcdNum / agintHyoujiKensu + 1) Then	
								%>			<option value="<%=apintIdx%>" selected><%=apintIdx%></option>
								<%		Else %>
											<option value="<%=apintIdx%>"><%=apintIdx%></option>
								<%		End If %>
								<%	Next %>
									</select>
									<FONT color=white>
									（<% = agintRcdNum/agintHyoujiKensu+1%> / <% = (Clng(aglngTotalData)+agintHyoujiKensu-1)\agintHyoujiKensu %>ページ）
									</FONT>
								</TD>
								</TR>	
						</TABLE>	
					</TD>
					<TD width=25% align=left>
					
					<%if (agblnResultFlg = BUTTON_BOTH) or (agblnResultFlg = BUTTON_NEXT) then%>
						<INPUT type="button" value="次のデータ" name=btnAfter style="WIDTH: 75px" width=75 
						onclick="frmMeisai.hidKensakuHoukou.value=1;ajDisable(true);afSetSentaku();afBackNext();">
						</TD>
					<%else%>
						</TD>
					<%end if%>
					
					<td>
						<INPUT type="button" value="プレビュー" name="btnPreview" style="WIDTH: 75px" width="75" onclick="ajDisable(true);afSetSentaku();if(afChkSentaku()){asOpenRpt();}">
					</td>

					</tr>
				</table>
					
			</td>
		</tr>
	</table>
	
	<!--見出し・明細部-->
	<table WIDTH="1050px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = GG_TABLE_TITLE %>">
			<td width="50px" height="14px" align="center">
				<font color="white">出力</font>
			</td>
			<td width="100px" height="14px" align="center">
				<font color="white">納品日</font>
			</td>
			<td width="260px" height="14px" align="center">
				<font color="white">振替先店舗名</font>
			</td>
			<td width="220px" height="14px" align="center">
				<font color="white">振替先部門名</font>
			</td>
			<td width="150px" height="14px" align="center">
				<font color="white">科目名</font>
			</td>
			<td width="80px" height="14px" align="center">
				<font color="white">管理番号</font>
			</td>			
			<td width="100px" height="14px" align="center">
				<font color="white">金額</font>
			</td>
			<td width="140px" height="14px" align="center">
				<font color="white">配送パターン名</font>
			</td>						
		</tr>
		
		<%For apintIdx = 0 to  ubound(agstrTblData,2)%>
			<tr height="10px" bgcolor="<% = GG_TABLE_FIELD %>">
				<!--出力-->
				<td width="50px" align="center">
					<%if agstrTblData(0,apintIdx) = "1" then%>
					<%agintPageCnt = agintPageCnt + 1%>
					<input type="checkbox" name="chkSentaku" value="<%=agstrTblData(0,apintIdx)%>" checked>
					<%else%>
					<input type="checkbox" name="chkSentaku" value="<%=agstrTblData(0,apintIdx)%>">
					<%end if%>
					<INPUT type="hidden" name="hidSentaku" value="<%=agstrTblData(0,apintIdx)%>">
				</td>
				<!--納品日-->
				<td width="100px" align="center"><%= trim(agstrTblData(1,apintIdx)) %>
				<INPUT type="hidden" name="hidNohinYMD" value="<%=trim(agstrTblData(1,apintIdx))%>"></td>
				<!--店舗名-->
				<td width="260px"><%= cfSetSpace(agstrTblData(3,apintIdx)) %>
				<INPUT type="hidden" name="hidTenpoCd" value="<%=trim(agstrTblData(2,apintIdx))%>"></td>
				<!--部門名-->
				<td width="220px"><%= cfSetSpace(agstrTblData(5,apintIdx)) %>
				<INPUT type="hidden" name="hidBumonCd" value="<%=trim(agstrTblData(4,apintIdx))%>"></td>
				<!--科目名-->
				<td width="150px"><%= cfSetSpace(agstrTblData(8,apintIdx)) %>
				<INPUT type="hidden" name="hidKamokuCd" value="<%=trim(agstrTblData(7,apintIdx))%>"></td>
				<!-- 管理番号 -->
			<%	If CStr(agstrTblData(9,apintIdx)) = "0" Then %>
				<td width="80px" align="right">&nbsp;
			<%	Else %>
				<td width="100px" align="right"><%= agstrTblData(9,apintIdx) %>
			<%	End If %>
					<input type="hidden" name="hidKanriNo" value="<%= agstrTblData(9,apintIdx) %>"></td>
				<!--金額-->
				<td width="100px" align="right"><%= formatnumber(agstrTblData(6,apintIdx),0) %></td>
				<!--配送パターン名-->
				<td width="140px"><%= cfSetSpace(agstrTblData(11,apintIdx)) %>
				<INPUT type="hidden" name="hidHaisouPaternCd" value="<%=trim(agstrTblData(10,apintIdx))%>"></td>				
			</tr>
		<%next%>
	</table>
	
	<INPUT type="hidden" name="hidKensakuHoukou" value=1>
	<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
	<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
	<INPUT type="hidden" name="hidHyoujiKensu" value="<% = agintHyoujiKensu %>">
	<INPUT type="hidden" name="hidPhase" value="1">
	<INPUT type="hidden" name="hidDispCnt" value="<%=Ubound(agstrTblData,2)%>">
	
	<INPUT type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">	<!--企業CD-->
	<INPUT type="hidden" name="selTenpo" value="<% = aglngTenpoCd %>">	<!--店舗CD-->
	<INPUT type="hidden" name="selBumon" value="<% = aglngBumonCd %>"> 	<!--部門CD-->
	<INPUT type="hidden" name="selKamoku" value="<% = aglngKamokuCd %>"><!--科目CD-->
	<INPUT type="hidden" name="txtKanriNumber" value="<% = cfSetZero(aglngKanriNumber) %>"> <!-- 管理番号 -->
	<INPUT type="hidden" name="selHaisouPatern" value="<% = aglngHaisouPaternCd %>"><!--配送ﾊﾟﾀｰﾝCD-->
	<INPUT type="hidden" name="selKbn" value="<% = aglngShutsuKbn %>">	<!--出力区分-->
	<INPUT type="hidden" name="radPage" value="<% = agintPage %>">	<!--出力区分-->
	<INPUT type="hidden" name="radSuryo" value="<% = agintSuryo %>">	
	<INPUT type="hidden" name="hidHakkoKbn" value="<%=agintHakkoKbn%>">	<!--発行区分-->
	<INPUT type="hidden" name="TaishoFrom_Year" value="<% = left(agstrNohinF,4) %>">	<!--納品日FROM-->
	<INPUT type="hidden" name="TaishoFrom_Month" value="<% = mid(agstrNohinF,5,2) %>">
	<INPUT type="hidden" name="TaishoFrom_Day" value="<% = right(agstrNohinF,2) %>">
	<INPUT type="hidden" name="TaishoTo_Year" value="<% = left(agstrNohinT,4) %>">		<!--納品日TO-->
	<INPUT type="hidden" name="TaishoTo_Month" value="<% = mid(agstrNohinT,5,2) %>">
	<INPUT type="hidden" name="TaishoTo_Day" value="<% = right(agstrNohinT,2) %>">
	<INPUT type="hidden" name="hidWKDate" value="<% = agstrWKDate %>">					<!--WKファイル更新日付-->
	<INPUT type="hidden" name="hidAllCnt" value="<% = agintAllCnt %>">					<!--ﾁｪｯｸ全件数-->
	<INPUT type="hidden" name="hidOutCnt" value="<% = agintAllCnt - agintPageCnt %>">	<!--ﾁｪｯｸ件数-->
	
	<INPUT type="hidden" name="radLayout" value="<% = request("radLayout") %>">	<!--ヘッダー-->
	<INPUT type="hidden" name="chkIrisu" value="<% = request("chkIrisu") %>">	<!--入数-->
	<INPUT type="hidden" name="chkTanka" value="<% = request("chkTanka") %>">	<!--単価-->
	<INPUT type="hidden" name="chkKingaku" value="<% = request("chkKingaku") %>">	<!--金額-->
	
	</form>
	</center>
	</body>
	</html>

<%
	call csChkChgVal("frmMeisai.chkSentaku")
end sub
%>

<script Language="JavaScript">
<!--
function afPreview()
{
		document.frmMeisai.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime') + '&radPage=' + <% =agintPage %> + '&radSuryo=' + <%= agintSuryo %>;
		document.frmMeisai.target = "RptFrame";
		frmMeisai.submit();
}

// 表示ページ選択セレクトボックス変更イベントハンドラ
function afMovePage(apHyoujiKensu,apintPage)
{
	ajDisable(true);
	document.frmMeisai.action='';
	document.frmMeisai.target='';
	document.frmMeisai.hidKensakuHoukou.value = 1;
	document.frmMeisai.hidRcdNumber.value = apHyoujiKensu * (apintPage - 2);
	document.frmMeisai.submit();
}

function ajDisable(bMode)
{
	if(bMode) {
		parent.fraCommand.imgHakko.setAttribute("disabled", true);
		parent.fraCommand.imgSaihakko.setAttribute("disabled", true);
		parent.fraCommand.imgHakko.src = "../images/hakko_disable.gif";
		parent.fraCommand.imgSaihakko.src = "../images/saihakko_disable.gif";
	} else {
		parent.fraCommand.imgHakko.removeAttribute("disabled");
		parent.fraCommand.imgSaihakko.removeAttribute("disabled");
		parent.fraCommand.imgHakko.src = "../images/hakko.gif";
		parent.fraCommand.imgSaihakko.src = "../images/saihakko.gif";
	}
	
	document.frmMeisai.btnAllSelect.disabled = bMode;
	document.frmMeisai.btnBreakSelect.disabled = bMode;
	document.frmMeisai.btnPreview.disabled = bMode;
	document.frmMeisai.selPage.disabled = bMode;

<%	Select Case agblnResultFlg
		Case BUTTON_NEXT %>
			document.frmMeisai.btnAfter.disabled = bMode;
<%		Case BUTTON_BACK %>
			document.frmMeisai.btnBefore.disabled = bMode;
<%		Case BUTTON_BOTH %>
			document.frmMeisai.btnBefore.disabled = bMode;
			document.frmMeisai.btnAfter.disabled = bMode;
<%	End Select %>
}
-->
</script>
