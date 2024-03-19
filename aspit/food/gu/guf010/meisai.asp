<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 008
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/23 Ver 001 版数を001とする  by 林田
'*				  : 2001/11/05 Ver 002 返品伝票の表示修正　by 山村
'*				  : 2003/03/20 Ver 003 照合する月度違いの明示　by toho大森
'*				  : 2010/07/26 Ver 004 金額表示区分追加　by 樋野
'*  　　　　　　　: 2011/09/16 Rev 11.9.16 金額非表示対応 by y.ikematsu
'*  　　　　　　　: 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
'*				 : Rev 23.4.19 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*				 : Rev 24.1.11 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim agintRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agstrTblData()				'検索結果データ
	Dim agblnResultFlg				'検索結果フラグ
	Dim agintHyoujiKensu			'検索結果の1ページ表示件数
	Dim agintKensakuHoukou			'検索方向
	Dim agstrNouhinbiF				'納品日From
	Dim agstrNouhinbiT				'納品日To
	Dim aglngKigyoCd				'企業CD
	Dim aglngSiiresakiCd			'仕入先CD
	Dim aglngEigyoshoCd				'仕入先営業所CD
	Dim aglngRuikei					'累計金額
	Dim agstrCalc()					'計算済み項目格納用配列
	Dim agintHyoujiList				'表示
	Dim agstrColor					'明細色
	Dim agintKingakuKubn			'画面金額表示区分
	Dim agintKingaku				'金額表示区分
    Dim agintOldFlg                 'レイアウト表示制御フラグ (0=新レイアウト 1=旧レイアウト)
    Dim agintChoaiFlg               '帳合仕入先フラグ

	Const CON_COLOR_NOSYUKKA = "LightGrey"
	Const CON_COLOR_NOKENPIN = "Khaki"

	'赤字表示用に追加
	Dim agstrFontColor					'文字列色
	Const CON_COLOR_GETUDOSAI = "Red"	'売上日の文字列色

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = SELLING_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


var SubWin

//ウインドウを開く・データセット
//※精算仕入日を追加
function asOpenWin(apstrMoji1,apstrMoji2,apstrMoji3,apstrMoji4,apstrMoji5,apstrMoji6,apstrMoji7,apstrMoji8,apstrMoji9,apstrMoji10,apstrMoji11,apstrMoji12,apstrMoji13,apstrMoji14,apstrChoaiFlg)
{

    SubWin = window.open("../guf020/default.asp?hdnSiireCD=" + apstrMoji1 + 
    "&hdnKigyoCD=" + apstrMoji2 + 
    "&hdnTenpoCD=" + apstrMoji3 +
    "&hdnUriagebi=" + apstrMoji4 +
    "&hdnDenpyoNo=" + apstrMoji5 +
    "&hdnNouhinbi=" + apstrMoji6 +
    "&hdnSai=" + apstrMoji7 +
    "&hdnShiirebi=" + apstrMoji8 +
    "&hdnKingakuKbn=" + apstrMoji9 +
    "&hdnKingakuHyoji=" + apstrMoji10 +
    "&hdnSaiZeinuki=" + apstrMoji11 +
    "&hdnSaiTax=" + apstrMoji12 +
    "&hdnJuchushiiresakiCD=" + apstrMoji13 +
    "&hdnJuchuEigyoshoCD=" + apstrMoji14 +
    "&isChoai=" + apstrChoaiFlg
    ,"SubWin2"
    ,"Width=789,Height=545,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
//	SubWin.moveTo(0,0);
}

//ウインドウを閉じる
function asWindowChk()
{
	if (SubWin==null){
		return true;
	}
	if (SubWin.closed){
		return true;
	}else{
		SubWin.close();
	}
}


//検索ボタン活性化
function jfCommandRedraw()
{
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKensaku.disabled=false;
}

function afMovePage(apHyoujiKensu, apRecCnt)
{
	asDisable(true);
	
	document.frmData.hidKensakuHoukou.value = 1;
	document.frmData.hidRcdNumber.value = apHyoujiKensu * (apRecCnt - 2);
	document.frmData.submit();
}

//-->
</script>

<%
	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'変数にセット
	call asDataSet

    '新旧レイアウトチェック
    call asformCheck

	'明細表示
	call asMeisaiHTML

End sub
%>

<%
Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  版数　　　: 002
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/25 Ver 001 版数を001とする  by 林田
'*			  : 2010/07/26 Ver 002 金額表示区分追加　by 樋野
'*			 : Rev 23.4.19 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
	'変数にセット
	
	'表示件数
	if Request("selHyoujiKensuList") <> "" then
		agintHyoujiKensu = Request("selHyoujiKensuList")
	else
		agintHyoujiKensu = Request("hidHyoujiKensu")
	end if
	
	'トータルデータ
	aglngTotalData	 = Request("hidTotalData")	

	'納品日From
	if Request("hidNouhinbiF") = "" then
		agstrNouhinbiF   = Request("TaishoFrom_Year") _
						   & "/" & Right("00" & Request("TaishoFrom_Month"),2) _
						   & "/" & Right("00" & Request("TaishoFrom_Day"),2)
	else
		agstrNouhinbiF   = Request("hidNouhinbiF")
	end if
	
	'納品日To
	if Request("hidNouhinbiT") = "" then
		agstrNouhinbiT   = Request("TaishoTo_Year") _
						   & "/" & Right("00" & Request("TaishoTo_Month"),2) _
						   & "/" & Right("00" & Request("TaishoTo_Day"),2)
	else
		agstrNouhinbiT   = Request("hidNouhinbiT")
	end if

	'企業
	if Request("hidKigyoCd") = ""  then
		aglngKigyoCd = Request("selKigyoList")
	else
		aglngKigyoCd = Request("hidKigyoCd")
	end if

	'仕入先コード
	aglngSiiresakiCd = Request("hidSiiresakiCd")

	'仕入先営業所コード
	if Request("hidSiiresakiEigyoCd") = "" then
		aglngEigyoshoCd = Request("selEigyoshoList")
	else
		aglngEigyoshoCd = Request("hidSiiresakiEigyoCd")
	end if
		
	'検索方向
	if Request("hidKensakuHoukou") = ""  then
		agintKensakuHoukou = 0
	else
		agintKensakuHoukou = Request("hidKensakuHoukou")
	end if

	'表示
	if Request("selHyoujiList") = ""  then
		agintHyoujiList = Request("hidHyoujiList")
	else
		agintHyoujiList = Request("selHyoujiList")
	end if

	'金額表示
	agintKingakuKubn = Request("radKingakuHyojiKubn")
	'本部金額
	if Request("radKingakuHyojiKubn") = "0" then
		'本部金額
		agintKingaku = 1
	'店舗金額
	else
		'店舗金額
		agintKingaku = 0
	end if

    '帳合先フラグ
    agintChoaiFlg = Request("isChoai")

End sub
%>

<%
Sub asformCheck()
'************************************************************************
'*  関数名　　: Sub asformCheck() 
'*  版数　　　: 001
'*  機能概要　: 検索条件に設定された売上日の日付（from）を元に検索結果の表示形式を以下に変更
'*            : ・検索結果に売上日が軽減税率開始日を含む月度開始日より前の場合
'*            :  ⇒旧レイアウトで表示
'*            : ・検索結果に売上日が軽減税率開始日を含む月度開始日以降の場合
'*            :  ⇒新レイアウトで表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
    Dim apStrSql
    Dim xlngTotalData
    'レイアウト表示制御フラグの初期化
    agintOldFlg	= 0

    'SQL発行
    apStrSql = ""
    apStrSql = apStrSql & "SELECT COUNT(M_企業仕入先.企業CD) "
    apStrSql = apStrSql & "  FROM M_企業選択 WITH(NOLOCK)"
    apStrSql = apStrSql & "  LEFT JOIN M_企業 WITH(NOLOCK)"
 	apStrSql = apStrSql & "    ON M_企業.企業CD = M_企業選択.企業CD "
    apStrSql = apStrSql & "  LEFT JOIN M_企業仕入先 WITH(NOLOCK)"
 	apStrSql = apStrSql & "    ON M_企業選択.仕入先CD = M_企業仕入先.仕入先CD  "
 	apStrSql = apStrSql & "   AND M_企業選択.企業CD = M_企業仕入先.企業CD "
    apStrSql = apStrSql & "  LEFT JOIN M_ｺﾝﾄﾛｰﾙ M ON M.ID = 1  "
    apStrSql = apStrSql & " WHERE M_企業選択.仕入先CD = " & Session("wk_ComCD") 
    if aglngKigyoCd<>"NOSELECT" then
        apStrSql = apStrSql & " AND M_企業選択.企業CD = " & aglngKigyoCd
    end if
    apStrSql = apStrSql & " AND '" & agstrNouhinbiF & "' < LEFT(DBO.FN_GETGETSUDOHANNI2(M.軽減税率開始日, IsNull(M_企業仕入先.締日, M_企業.締日), 1), 10)"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(apStrSql,xlngTotalData,agstrTblData,True)

    'Dbエラー時処理
    if agblnResultFlg = SQL_NG then
		call csOutputLogTxt(err.number, "asformCheck(meisai.asp):" & err.Description, "Error", "guf010")
		call asErrorHTML_DATA(SQL_NG)
		exit sub
    else
        if Cint(agstrTblData(0,0)) > 0 then 
            '旧レイアウトを表示
            agintOldFlg = 1
        end if
    end if

End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 003
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'*			  : 2001/04/12 Ver 002 自営業所のみ対象とするように修正 by 山村
'*			  : 2010/07/26 Ver 003 金額表示区分追加　by 樋野
'*  　　　　　: 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
'*			 : Rev 23.4.19 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*           : Rev 24.1.11 V2A9-861トーホー様買掛システム（2次フェーズ）（s-1263） by 村山
'************************************************************************
	Dim agstrSql 
	Dim apstrWhere
	Dim aglngSiiresakiEigyoCd
	Dim aglngKigyoCdFrom
	Dim aglngKigyoCdTo
	
	if aglngEigyoshoCd  <> "" then
		aglngSiiresakiEigyoCd = aglngEigyoshoCd 
	else
        if Request("isChoai") = "1" then
            aglngSiiresakiEigyoCd = 9999
        else
            aglngSiiresakiEigyoCd = Session("wk_BrcCD")
        end if
	end if
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	
	if aglngKigyoCd = "NOSELECT" then
		aglngKigyoCdFrom = 0
		aglngKigyoCdTo = 99999999
	else
		aglngKigyoCdFrom = aglngKigyoCd
		aglngKigyoCdTo = aglngKigyoCd
	end if		
	'SQL文作成

    If Request("isChoai") = "1" Then
    	agstrSql = "execute PU_売掛照会_帳合用 " & aglngKigyoCdFrom & "," & aglngKigyoCdTo & "," & _
                aglngSiiresakiCd & "," & _
                aglngSiiresakiEigyoCd & ",'" & _
                agstrNouhinbiF & "','" & _
                agstrNouhinbiT & "'," & agintHyoujiList & "," & agintKingaku
    Else
        agstrSql = "execute PU_売掛照会 " & aglngKigyoCdFrom & "," & aglngKigyoCdTo & "," & _
                aglngSiiresakiCd & "," & _
                aglngSiiresakiEigyoCd & ",'" & _
                agstrNouhinbiF & "','" & _
                agstrNouhinbiT & "'," & agintHyoujiList & "," & agintKingaku & "," & _
                Session("wk_BrcCD")
    End If
	'検索データの取得
	agblnResultFlg = cfMkSearchTbl(agstrSql,agintKensakuHoukou,Cint(agintHyoujiKensu),agintRcdNum,aglngTotalData,agstrTblData,True)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		aglngTotalData = 0
		call asErrorHTML_DATA(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】:" & agstrSql, "Error", "guf010")
		call asErrorHTML_DATA(SQL_NG)
		exit sub
	case else
	'HTML文作成
	
		'対象レコードまでの累計を求める(最初のレコードでない時のみ)
		if agintRcdNum<>0 then
			if asMakeRuikeiData(agstrSql,agintHyoujiList,True) = false then 
				call asErrorHTML_DATA(SQL_NG)
				exit sub
			end if
		end if
			
		'対象レコードの買掛金額・差異金額・累計を求める
		call asGetCalcData

		'差額のみが選択されて、差額が0の場合は表示しない
'		if Cint(agintHyoujiList) = 1 and (aglngRuikei = 0) then 
'			agblnResultFlg = SQL_DATA_NONE
		'検索データ総数設定
'			aglngTotalData = 0
'			call asErrorHTML_DATA(SQL_DATA_NONE)
'			exit sub
'		end if
		'検索データ総数設定
		call asEditHTML
	end select	
End sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 003
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田 
'*  　　　　　: 2003/03/24 Ver 002 月度違いデータの赤字表示機能の説明追加　by toho大森
'*			  : 2010/07/26 Ver 003 金額表示区分追加　by 樋野
'*			 : Rev 23.4.19 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'************************************************************************
	'HTML作成
	Dim apintIdx
	
	%>
	
	<BODY onload="jfCommandRedraw();" onUnload="asWindowChk();">

	<!--ボタン・件数部-->
	<TABLE ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<FORM action="meisai.asp" method="post" name="frmBtnData" target="fraMeisai">
		<TR>

			<TD align="center">
		<% '700px→100% %>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%" height="20px">
			<TR>
	<%
	'ページ判定処理
	select case agblnResultFlg
	
	'初回検索時,残りデータ無しの処理
	case BUTTON_NONE,BUTTON_NEXT
	%>
				<% '35→40 %>
				<TD width="40%"></TD>
	<%
	'最後,途中のページのときの処理
	case BUTTON_BACK,BUTTON_BOTH
	%>
				<% '35→40 %>
				<TD  width="40%" align="right">　
					<INPUT type="button" value="前のデータ" name="btnBefore" style="WIDTH: 75px" width="75px"
					onclick="frmData.hidKensakuHoukou.value = 2;frmData.submit();">
				</TD>
	<%	
	end select
	%>
				<% '30→20 %>
				<TD width="20%" align="center">
					<TABLE width="200px" BORDER="1" CELLSPACING="0" CELLPADDING="0"
						   bordercolor		=<% = SELLING_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = SELLING_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = SELLING_TABLE_BORDERCOLORLIGHT %>>
							<TR>		
							<TD NOWRAP ALIGN="center" bgcolor=<% = SELLING_TABLE_TITLE %> height="21px">
								<FONT color=white>件数：</FONT>
								<FONT color=white><STRONG><% = aglngTotalData %></STRONG></FONT>
								<FONT color=white>件</FONT>
								<select name="selPage" onChange="afMovePage(<%=agintHyoujiKensu%>,this.value);"> 
							<%	For apintIdx = 1 To CLng((CLng(aglngTotalData) + agintHyoujiKensu - 1) \ agintHyoujiKensu) 
									If apintIdx = CLng(agintRcdNum / agintHyoujiKensu + 1) Then	
							%>			<option value="<%=apintIdx%>" selected><%=apintIdx%></option>
							<%		Else %>
										<option value="<%=apintIdx%>"><%=apintIdx%></option>
							<%		End If %>
							<%	Next %>
								</select>
								<FONT color=white>（<% = agintRcdNum/agintHyoujiKensu+1%> / <% = (Clng(aglngTotalData)+agintHyoujiKensu-1)\agintHyoujiKensu %>ページ）</FONT>								
							</TD></TR>	
					</TABLE>	
				</TD>
				<% '15→10 %>
				<TD width="10%" align="left">
	<%
	if (agblnResultFlg = BUTTON_BOTH) or (agblnResultFlg = BUTTON_NEXT) then
	%>
				<INPUT type="button" value="次のデータ" name="btnAfter" style="WIDTH: 75px" width="75" 
				onclick="frmData.hidKensakuHoukou.value = 1;frmData.submit();">
	<%	
	end if	
	%>
				</TD>
				<% '20→30 %>
				<TD width="30%" align="left">
					<table width="100%" height="20px" BORDER="0" CELLSPACING="0" CELLPADDING="0"><tr>
						<td bgcolor="<%=CON_COLOR_NOSYUKKA%>" width="10%">&nbsp;</td>
						<% '40→15 %>
						<td width="15%">未出荷</td>
						<td bgcolor="<%=CON_COLOR_NOKENPIN%>" width="10%">&nbsp;</td>
						<% '40→15 %>
						<td width="15%">未検品</td>
						<% '2列追加 %>
						<td width="10%"><FONT COLOR="<%=CON_COLOR_GETUDOSAI%>">赤字</FONT></td>
						<td width="40%">売掛月度違い</td>
					</tr></table>
				</TD>
			</TR>
		</TABLE>			
	<%

	call asKekkaTbl	
	
	%>

	</TD>
	</TR>

		<FORM action="meisai.asp" method="post" name="frmData" target="fraMeisai">
			<INPUT type="hidden" name="hidKensakuHoukou" value=2>
			<INPUT type="hidden" name="hidRcdNumber" value=<% = agintRcdNum %>>
			<INPUT type="hidden" name="hidTotalData" value=<% = aglngTotalData %>>
			<INPUT type="hidden" name="hidHyoujiKensu" value=<% = agintHyoujiKensu %>>
			<INPUT type="hidden" name="hidNouhinbiF" value=<% = agstrNouhinbiF %>>
			<INPUT type="hidden" name="hidNouhinbiT" value=<% = agstrNouhinbiT %>>
			<INPUT type="hidden" name="hidKigyoCd" value=<% = aglngKigyoCd %>>
			<INPUT type="hidden" name="hidSiiresakiCd" value=<% = aglngSiiresakiCd %>>
			<INPUT type="hidden" name="hidHyoujiList" value=<% = agintHyoujiList %>>
			<INPUT type="hidden" name="radKingakuHyojiKubn" value="<%=Request("radKingakuHyojiKubn")%>">
			<INPUT type="hidden" name="hidSiiresakiEigyoCd" value=<% = aglngEigyoshoCd %>>
			<INPUT type="hidden" name="isChoai" value=<%=Request("isChoai")%>>
		</FORM>
		

		<form action ="../guf020/default.asp" method="post" name="frmMeisai" target="sub" onsubmit="return false">
			<INPUT type="hidden" name="hdnSiireCD">			
			<INPUT type="hidden" name="hdnKigyoCD">			
			<INPUT type="hidden" name="hdnTenpoCD">			
			<INPUT type="hidden" name="hdnNouhinbi">			
			<INPUT type="hidden" name="hdnDenpyoNo">			
			<INPUT type="hidden" name="hdnSai">			
			<INPUT type="hidden" name="hdnKingakuKbn">
            <INPUT type="hidden" name="isChoai" value=<%=Request("isChoai")%>>	
		</form>
	</table>

	</BODY>
	</HTML>

<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 003
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: apintKensakuHoukou : 検索方向	
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/23 Ver 001 版数を001とする  by 林田
'*  　　　　　: 2003/03/20 Ver 002 売上日の表示機能修正　by toho大森
'*			  : 2010/07/26 Ver 003 金額表示区分追加　by 樋野
'*  　　　　　: 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
	Dim apintCounter	'ループカウンタ
	Dim xDispKingaku
	
	%>
	<table WIDTH="950px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
									bordercolor=<% = SELLING_TABLE_BORDERCOLOR %> 
									bordercolordark=<% = SELLING_TABLE_BORDERCOLORDARK %> 
									bordercolorlight=<% = SELLING_TABLE_BORDERCOLORLIGHT %>>
		<tr height="30px" >
			<td noWrap width="70px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">売上日</font>
			</td>
			<td noWrap width="70px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">出荷日</font>
			</td>
			<td noWrap width="180px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">企業名</font>
			</td>
			<td noWrap width="40px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">店舗<br>コード</font>
			</td>
			<td noWrap width="150px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">店舗名</font>
			</td>
			<td noWrap width="70px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">伝票番号</font>
			</td>
            <% if agintChoaiFlg = 1 Then %>
                <td noWrap width="70px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">受注仕入先名</font>
			    </td>
                <td noWrap width="70px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">受注営業所名</font>
			    </td>
            <% end if %>
            <% if agintOldFlg = 1 Then %>
			    <td noWrap width="70px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">出荷金額</font>
			    </td>
			    <td noWrap width="70px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">買掛金額</font>
			    </td>
			    <td noWrap width="70px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">差異金額</font>
			    </td>
            <% else %>
			    <td noWrap width="90px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">出荷税抜金額</font>
			    </td>
                <td noWrap width="80px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">出荷消費税</font>
			    </td>
            	<td noWrap width="90px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">買掛税抜金額</font>
			    </td>
            	<td noWrap width="80px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">買掛消費税</font>
			    </td>
            	<td noWrap width="90px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">差異税抜金額</font>
			    </td>
            	<td noWrap width="80px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">差異消費税</font>
			    </td>
            <% end if %>

			<td noWrap width="90px" bgcolor=<% = SELLING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">差異金額累計</font>
			</td>
			</td>
			<td noWrap width="70px"bgcolor=<% = SELLING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">自社<br>伝票番号</font>
			</td>
		</tr>
<%

		for apintCounter = 0 to ubound(agstrTblData,2)
			
			if agstrCalc(1,apintCounter) = 0 then
				agstrColor = SELLING_TABLE_FIELD
			else
				agstrColor = SELLING_TABLE_FIELD
			end if
			if isNull(agstrTblData(11,apintCounter)) then 
			'未検品
				agstrColor = CON_COLOR_NOKENPIN
			end if
			if isNull(agstrTblData(12,apintCounter)) then 
			'未出荷
				agstrColor = CON_COLOR_NOSYUKKA
			end if

			'売掛月度に差異があるデータの売上日を赤字表示する
			if agstrTblData(14,apintCounter) = 1 then 
				agstrFontColor = CON_COLOR_GETUDOSAI
			else
				agstrFontColor = "Black"
			end if
			
			If CStr(agstrTblData(18,apintCounter)) = 1 and agintKingaku=0 Then 
				xDispKingaku="1"
			else
				xDispKingaku="0"
			end if

%>
			<tr>
				<!-- 売上日 -->	
<%					'売上日がNULLの場合、精算仕入日を表示する
				if isNull(agstrTblData(0,apintCounter)) then %> 
					<td noWrap bgcolor=<% = agstrColor %> 
								ALIGN="left"><FONT color=<% = agstrFontColor %>>
								<%= cfSetSpace(agstrTblData(13,apintCounter)) %></FONT>
					</td>
<%					else %> 
					<td noWrap bgcolor=<% = agstrColor %> 
								ALIGN="left"><FONT color=<% = agstrFontColor %>>
								<%= cfSetSpace(agstrTblData(0,apintCounter)) %></FONT>
					</td>
<%					end if %> 
				<!-- 出荷日 -->	
				<td noWrap bgcolor=<% = agstrColor %> 
									ALIGN="left"><%= cfSetSpace(agstrTblData(8,apintCounter)) %>
				</td>
				<!-- 企業名 -->	
				<td bgcolor=<% = agstrColor %> 
									ALIGN="left"><%= cfSetSpace(agstrTblData(9,apintCounter)) %>
				</td>
				<!-- 店舗CD -->			
				<td noWrap bgcolor=<% = agstrColor %> 
									ALIGN="right"><%= cfSetSpace(agstrTblData(1,apintCounter)) %>
				</td>
				<!-- 店舗名 -->			
				<td bgcolor=<% = agstrColor %> 
									ALIGN="left"><%= cfSetSpace(agstrTblData(2,apintCounter)) %>
				</td>
				<!-- 伝票番号 -->			
				<td noWrap bgcolor=<% = agstrColor %> 
									ALIGN="right">
<%					'精算仕入日も売掛明細画面へPOSTする－月度JOIN条件が無い売上日(17番目)・精算仕入日(18番目)を使用 %>
					<a href="JavaScript:asOpenWin('<%=aglngSiiresakiCd%>',
													'<%=agstrTblData(10,apintCounter)%>',
													'<%=agstrTblData(1,apintCounter)%>',
													'<%=agstrTblData(16,apintCounter)%>',
													'<%=agstrTblData(3,apintCounter)%>',
													'<%=agstrTblData(8,apintCounter)%>',
													'<%=agstrCalc(1,apintCounter)%>',
													'<%=agstrTblData(17,apintCounter)%>',
													'<%=agintKingakuKubn%>','<%=xDispKingaku%>',
                                                    '<%=agstrTblData(23,apintCounter)%>',
                                                    '<%=agstrTblData(24,apintCounter)%>',
                                                    '<%=agstrTblData(25,apintCounter)%>',
                                                    '<%=agstrTblData(26,apintCounter)%>',
                                                    '<%=agintChoaiFlg%>',);">
													<%= agstrTblData(3,apintCounter) %>
					</a>
				</td>
                <% if agintChoaiFlg = 1 Then %>
                	    <!-- 受注仕入先名 -->			
				    <td bgcolor=<% = agstrColor %> 
									    ALIGN="left"><%= cfSetSpace(agstrTblData(27,apintCounter)) %>
				    </td>
                        <!-- 受注営業所名 -->			
				    <td bgcolor=<% = agstrColor %> 
									    ALIGN="left"><%= cfSetSpace(agstrTblData(28,apintCounter)) %>
				    </td>
                <% end if %>
                <% if agintOldFlg = 1 Then %>
					<!-- 出荷金額 -->			
					<td noWrap bgcolor=<% = agstrColor %> 
										ALIGN="right">
										<% ' --- upd sta Rev 11.9.16 --- 
										    If CStr(agstrTblData(18,apintCounter)) = 1 and agintKingaku=0 Then %>
											    &nbsp;
										<% Else 
											    Response.Write FormatNumber(cfSetZero(agstrCalc(3,apintCounter)),0)
										    End If
										    ' --- upd end Rev 11.9.16 --- %>
					</td>
					<!-- 買掛金額 -->
					<td noWrap bgcolor=<% = agstrColor %> 
										ALIGN="right">
										<% ' --- upd sta Rev 11.9.16 --- 
										    If CStr(agstrTblData(18,apintCounter)) = 1 and agintKingaku=0 Then %>
											    &nbsp;
										<% Else
											    Response.Write FormatNumber(cfSetZero(agstrCalc(0,apintCounter)),0)
										    End If
										    ' --- upd end Rev 11.9.16 --- %>
					</td>
					<!-- 差異金額 -->		
					<td noWrap bgcolor=<% = agstrColor %> 
										ALIGN="right">
										<% ' --- upd sta Rev 11.9.16 --- 
										    If CStr(agstrTblData(18,apintCounter)) = 1 and agintKingaku=0 Then %>
											    &nbsp;
										<% Else
											    Response.Write FormatNumber(cfSetZero(agstrCalc(1,apintCounter)),0)
										    End If
										    ' --- upd end Rev 11.9.16 --- %>
					</td>
                <% else %>
					<!-- 出荷税抜金額 -->		
					<td noWrap bgcolor=<% = agstrColor %> 
										ALIGN="right">
										<% If CStr(agstrTblData(18,apintCounter)) = 1 and agintKingaku=0 Then %>
										&nbsp;
										<% Else Response.Write FormatNumber(cfSetZero(agstrTblData(19,apintCounter)),0) End If %>
					</td>
					<!-- 出荷消費税 -->		
					<td noWrap bgcolor=<% = agstrColor %> 
										ALIGN="right">
										<% If CStr(agstrTblData(18,apintCounter)) = 1 and agintKingaku=0 Then %>
										&nbsp;
										<% Else Response.Write FormatNumber(cfSetZero(agstrTblData(20,apintCounter)),0) End If %>
					</td>
					<!-- 買掛税抜金額 -->		
					<td noWrap bgcolor=<% = agstrColor %> 
										ALIGN="right">
										<% If CStr(agstrTblData(18,apintCounter)) = 1 and agintKingaku=0 Then %>
										&nbsp;
										<% Else Response.Write FormatNumber(cfSetZero(agstrTblData(21,apintCounter)),0) End If %>
					</td>
					<!-- 買掛消費税 -->		
					<td noWrap bgcolor=<% = agstrColor %> 
										ALIGN="right">
										<% If CStr(agstrTblData(18,apintCounter)) = 1 and agintKingaku=0 Then %>
										&nbsp;
										<% Else Response.Write FormatNumber(cfSetZero(agstrTblData(22,apintCounter)),0) End If %>
					</td>
					<!-- 差異税抜金額 -->		
					<td noWrap bgcolor=<% = agstrColor %> 
										ALIGN="right">
										<% If CStr(agstrTblData(18,apintCounter)) = 1 and agintKingaku=0 Then %>
										&nbsp;
										<% Else Response.Write FormatNumber(cfSetZero(agstrTblData(23,apintCounter)),0) End If %>
					</td>
					<!-- 差異消費税 -->		
					<td noWrap bgcolor=<% = agstrColor %> 
										ALIGN="right">
										<% If CStr(agstrTblData(18,apintCounter)) = 1 and agintKingaku=0 Then %>
										&nbsp;
										<% Else Response.Write FormatNumber(cfSetZero(agstrTblData(24,apintCounter)),0) End If %>
					</td>
                <% end if %>

				<!-- 差異累計金額 -->
				<td noWrap bgcolor=<% = agstrColor %> 
									ALIGN="right">
									<% ' --- upd sta Rev 11.9.16 --- 
										If CStr(agstrTblData(18,apintCounter)) = 1 and agintKingaku=0 Then %>
											&nbsp;
									<% Else
											Response.Write FormatNumber(cfSetZero(agstrCalc(2,apintCounter)),0)
										End If
										' --- upd end Rev 11.9.16 --- %>
				</td>
				<!-- 自社伝票番号 -->
				<td noWrap bgcolor=<% = agstrColor %> 
									ALIGN="right">
									<%= cfSetSpace(agstrTblData(7,apintCounter)) %>
				</td>
			</tr>
<%
		next
%>

<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp" method="POST" name="frmMenu" target="_parent">
</form>
	
<!--ﾛｸﾞｲﾝID入力画面に戻る-->
<form action="<%=Application("Food_To_Portal")%>" method="POST" name="frmLogin" target="_parent" onsubmit="return false">
</form>
	</table>
<%
end sub
%>


<%
Sub asErrorHTML_DATA(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_NM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 林田
'************************************************************************

	'HTML作成
%>
	<body onload="jfCommandRedraw();">
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
	<center>
<%	if apintErrorNumber = SQL_DATA_NONE then%>	
		<font color="red"><strong>検索データはありませんでした</strong></font>
<%	else%>	
		<font color="red"><strong>処理がタイムアウトになりました<br>時間をおいて再度実行してください</strong></font>	
<%	end if%>	
	</center>
	</td></tr></table>
	</body>
	</html>
<%	
end sub
%>

<%
function asMakeRuikeiData(apstrSql,apintHyoji,apDBcon)
'************************************************************************
'*  関数名　　: function asMakeRuikeiData() 
'*  版数　　　: 001
'*  機能概要　: 対象レコードまでの累計を求める 
'*  引数　　　: apstrSql    : SQL文字列
'*  　　　　　: apintHyoji  : 1→表示ありのみ,それ以外→全伝票
'*  　　　　　: apDBcon     : True=データベース接続解除あり, False=なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/26 Ver 001 版数を001とする  by 林田
'*			  : Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 藤本
'************************************************************************
	
	Dim aplngIdx		'ループカウンタ
	Dim aplngSai		'差異金額
	Dim aplngKaikake	'買掛金額
	Dim aplngKeisanWK	'計算用ワーク
	
	'初期クリア
	aglngRuikei = 0
	asMakeRuikeiData = false

	if apDBcon = true then 
		'データベース接続
		if cfConnectDatabase = false then
			aglngRuikei = 0
			exit function
		end if
	end if

	objRS.Open apstrSql,objConn,3

	If ERR.NUMBER = 0 Then
		CALL csInsLog(0,apstrSql,objRS.RecordCount,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		CALL csInsLog(0,apstrSql,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		exit function
	End If

	if objRS.EOF = true then
		'検索データ無し
		aglngRuikei = 0
	else
		'対象レコードまで計算する
		for aplngIdx = 0 to  cint(agintRcdNum) - 1

			'買掛金額
			aplngKeisanWK = 0
            if agintOldFlg = 1 then
			    if (not(isnull(objRS(5))) or objRS(5) <> "") then
				    aplngKeisanWK = objRS(5)
			    end if
            else
                '軽減税率開始後レイアウト(買掛税抜金額+買掛消費税)
                aplngKeisanWK = CLng(objRS(21)) + CLng(objRS(22))
            end if
			if objRS(6) = "1" then
				aplngKaikake = Clng(aplngKeisanWK) * (-1)
			else
				aplngKaikake = aplngKeisanWK
			end if
			
			'差異金額計算
			aplngKeisanWK = 0
            if agintOldFlg = 1 then
			    if (not(isnull(objRS(4))) or objRS(4) <> "") then
				    aplngKeisanWK = objRS(4)
			    end if
            else
                '軽減税率開始後レイアウト(出荷税抜金額+出荷消費税)
                aplngKeisanWK = CLng(objRS(19)) + CLng(objRS(20))
            end if
			if objRS(6) = "1" then
				aplngKeisanWK = Clng(aplngKeisanWK) * (-1)
			end if
			aplngSai = Clng(aplngKeisanWK) - Clng(aplngKaikake)

			'累計計算
			aglngRuikei = Clng(aglngRuikei) + Clng(aplngSai)
			
			objRS.MoveNext 
			
		next 
		
	end if	

	if apDBcon = true then 
		'データベース接続解除
		call cfCloseDatabase
	else
		objRS.Close
	end if

	asMakeRuikeiData = true

end function
%>

<%
Sub asGetCalcData()
'************************************************************************
'*  関数名　　: Sub asGetCalcData() 
'*  版数　　　: 001
'*  機能概要　: 対象レコードの累計を求める 
'*  引数　　　: apstrSql : SQL文字列
'*  　　　　　: apDBcon  : True=データベース接続解除あり, False=なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/26 Ver 001 版数を001とする  by 林田
'*  　　　　　: 2019/05/27 Rev 19.5.27 No.18_015 軽減税率対応(s-57) by 石川
'************************************************************************
	Dim apintCounter	'ループカウンタ
	Dim aplngKeisanWK	'計算用ワーク
	Dim aplngKeisanWK2	'計算用ワーク

	redim agstrCalc(3,ubound(agstrTblData,2))

	for apintCounter = 0 to ubound(agstrTblData,2)
			
        '旧レイアウト 
        if agintOldFlg = 1 then
		    '買掛金額
		    aplngKeisanWK = cfSetZero(agstrTblData(5,apintCounter))
		    aplngKeisanWK2 = cfSetZero(agstrTblData(4,apintCounter))
        '新レイアウト
        else
            '新レイアウト (買掛税抜金額+買掛消費税)
		    aplngKeisanWK = cfSetZero(Clng(agstrTblData(21,apintCounter)) + Clng(agstrTblData(22,apintCounter)))
            '新レイアウト (出荷税抜金額+出荷消費税)
		    aplngKeisanWK2 = cfSetZero(Clng(agstrTblData(19,apintCounter)) + Clng(agstrTblData(20,apintCounter)))

        end if

		if agstrTblData(6,apintCounter) = "1" then
			agstrCalc(0,apintCounter) = Clng(aplngKeisanWK) * (-1)
			agstrCalc(3,apintCounter) = Clng(aplngKeisanWK2) * (-1)            
            if agintOldFlg = 0 then
                agstrTblData(19,apintCounter) = Clng(agstrTblData(19,apintCounter)) * (-1)
                agstrTblData(20,apintCounter) = Clng(agstrTblData(20,apintCounter)) * (-1)
                agstrTblData(21,apintCounter) = Clng(agstrTblData(21,apintCounter)) * (-1)
                agstrTblData(22,apintCounter) = Clng(agstrTblData(22,apintCounter)) * (-1)
                agstrTblData(23,apintCounter) = Clng(agstrTblData(23,apintCounter)) * (-1)
                agstrTblData(24,apintCounter) = Clng(agstrTblData(24,apintCounter)) * (-1)
            end if
		else
			agstrCalc(0,apintCounter) = Clng(aplngKeisanWK)
			agstrCalc(3,apintCounter) = Clng(aplngKeisanWK2) 
		end if
			
		'差異金額計算
'		aplngKeisanWK = cfSetZero(agstrTblData(4,apintCounter))
		agstrCalc(1,apintCounter) = Clng(agstrCalc(3,apintCounter)) - Clng(agstrCalc(0,apintCounter))
		
		'累計計算
		aglngRuikei = Clng(aglngRuikei) + Clng(agstrCalc(1,apintCounter))
		agstrCalc(2,apintCounter) = aglngRuikei

	next

end sub
%>	

<SCRIPT language="JavaScript">
<!--
function asDisable(bMode)
{
<%	Select Case Clng(agblnResultFlg)
		Case BUTTON_BACK %>
			// 前ページがある場合
			frmBtnData.btnBefore.disabled = bMode;
<%		Case BUTTON_NEXT %>
			// 次ページがある場合
			frmBtnData.btnAfter.disabled = bMode;
<%		Case BUTTON_BOTH %>
			// 前後ページがある場合
			frmBtnData.btnBefore.disabled = bMode;
			frmBtnData.btnAfter.disabled = bMode;
<%	End Select %>

	frmBtnData.selPage.disabled = bMode;
}
//-->
</SCRIPT>
