<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2001/04/13 Ver 001 版数を001とする  by 林田
'*              : 2001/11/05 Ver 002 返品伝票の表示修正　by 山村
'*              : 2003/03/25 Ver 003 照合する月度違いの明示　by toho大森
'*              : 2005/11/09 Rev 5.11.11 検索条件に店舗選択を追加 by 安倍
'*              : 2007/01/23 Rev 7.1.19 FCザー対応 by 香山
'*              : Rev 14.4.22 仕入訂正(新OR旧)画面起動判断処理追加 by 西野
'*              : Rev 19.5.08 軽減税率対応(s-57)のため処理を追加 by 小川
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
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
	Dim aglngRuikei					'累計金額
	Dim agstrCalc()					'計算済み項目格納用配列
	Dim agintHyoujiList				'表示
	Dim aglngTenpoCd				'店舗CD
	Dim agintKingaku                '金額表示
    Dim agintOldFlg                 'レイアウト表示制御フラグ (0=新レイアウト 1=旧レイアウト)
	
	Const CON_COLOR_NOSYUKKA = "Khaki"
	Const CON_COLOR_NOKENPIN = "LightGrey"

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
	<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


var SubWin

//ウインドウを開く・データセット
//※売上日を追加
//※売上日を追加
function asOpenWin(apstrMoji1,apstrMoji2,apstrMoji3,apstrMoji4,apstrMoji5,apstrMoji6,apstrMoji7,apstrMoji8)
{
    SubWin = window.open("../gkf130/default.asp?hdnDenpyoNo=" + apstrMoji1 +
    "&hdnKigyoCD=" + apstrMoji2 +
    "&hdnTenpoCD=" + apstrMoji3 +
    "&hdnShiiresakiCD=" + apstrMoji4 +
    "&hdnKingakuKbn=" + apstrMoji5 +
    "&hdnProcID=" + apstrMoji6 +
    "&hdnUriagebi=" + apstrMoji7 +
    "&hdnSeisanbi=" + apstrMoji8 
    ,"SubWin2"
    ,"Width=789,Height=545,toolbar=no,menubar=no,scrollbar=no,status=no,location=no,resizable=yes");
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
	parent.fraCommand.imgKensaku.removeAttribute("disabled");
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
Sub asformCheck()
'************************************************************************
'*  関数名　　: Sub asformCheck() 
'*  版数　　　: 001
'*  機能概要　: 検索条件に設定された精算仕入日の日付（from）を元に検索結果の表示形式を以下に変更
'*            : ・検索結果に精算仕入日が「2019/10/01」以前のものが含まれていた場合
'*            :  ⇒旧レイアウトで表示
'*            : ・検索結果に精算仕入日が「2019/10/01」以前のものが含まれていない場合
'*            :  ⇒新レイアウトで表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2019/04/26 Ver 001 版数を001とする
'*              Rev 19.5.08 軽減税率対応(s-57)のため処理を追加 by 小川
'************************************************************************
    Dim apStrSql
    
    'レイアウト表示制御フラグの初期化
    agintOldFlg	= 0

    'SQL発行
	apStrSql = " SELECT"  & _
               " COUNT(*)" & _
               " FROM M_企業仕入先 S" & _
               " LEFT JOIN M_ｺﾝﾄﾛｰﾙ M" & _
               " ON M.ID=1" & _
               " WHERE 企業CD = " & Session("wk_ComCD")

               if aglngSiiresakiCd <> 0 then
                    apStrSql = apStrSql & " AND 仕入先CD = " & aglngSiiresakiCd
               end if

               apStrSql = apStrSql & " AND '" & agstrNouhinbiF & "' < LEFT(DBO.FN_GETGETSUDOHANNI2(M.軽減税率開始日, S.締日,1),10)"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(apStrSql,aglngTotalData,agstrTblData,True)

    'Dbエラー時処理
    if agblnResultFlg = SQL_NG then
		call csOutputLogTxt(err.number, "asformCheck(meisai.asp):" & err.Description, "Error", "gkf120")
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
Sub asDataSet()
'************************************************************************
'*  関数名　　: Sub asDataSet() 
'*  版数　　　: 001
'*  機能概要　: 変数に項目の値をセットする
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/13 Ver 001 版数を001とする  by 林田
'*      　　　: 2007/01/19 Rev 7.1.19 FCザー対応 by 香山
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

	'企業コード
	'GKF122
	if Request("hidProcID") = "GKF122" then
		'選択なし
		if Request("selKigyo") = "-1" then
			aglngKigyoCd = 0
		'自企業
		elseif Request("selKigyo") = "0" then
			aglngKigyoCd = Session("wk_ComCD")
		'FC企業
		else
			aglngKigyoCd = Request("selKigyo")
		end if
	'GKF120
	else
		'セッションより
		aglngKigyoCd = Session("wk_ComCD")
	end if

	'仕入先コード
	if Request("hidSiiresakiCd") = ""  then
		'aglngSiiresakiCd = Request("selShiiresaki")
		if Request("selShiiresaki") = "NOSELECT" Then
			aglngSiiresakiCd = 0
		else
			aglngSiiresakiCd = Request("selShiiresaki")
		end if
	else
		aglngSiiresakiCd = Request("hidSiiresakiCd")
	end if

	' 店舗コード
	If Request("hidTenpoCd") = "" Then
		If Request("selTenpo") = "NOSELECT" Then
			aglngTenpoCd = 0
		Else
			aglngTenpoCd = CLng(Request("selTenpo"))
		End If
	Else
		aglngTenpoCd = CLng(Request("hidTenpoCd"))
	End If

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
	'本部
	if Request("hidTenpoFlg") = "3" then
		'FC
		if Request("hidFCKbunFlg") = "1" then
			'本部金額
			if Request("radKingakuHyojiKubn") = "0" then
				'本部金額
				agintKingaku = 1
			'店舗金額
			else
				'店舗金額
				agintKingaku = 0
			end if
		else
			'本部金額
			agintKingaku = 1
		end if		
	'店舗
	else
		'店舗金額
		agintKingaku = 0
	end if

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
'*  更新履歴　: 2001/04/13 Ver 001 版数を001とする  by 林田
'*            : 2005/11/09 Rev 5.11.11 検索条件に店舗検索を追加 by 安倍
'*      　　　: 2007/01/19 Rev 7.1.19 FCザー対応 by 香山
'*			  : Rev 19.5.08 軽減税率対応(s-57)のため処理を追加 by 小川
'*              レイアウト表示制御フラグを追加
'************************************************************************
	Dim agstrSql 
	Dim apstrWhere
	
	'検索開始レコード位置設定
	agintRcdNum = Request("hidRcdNumber")
	
	'SQL文作成
	agstrSql = "execute PK_買掛照合 " & aglngKigyoCd & ","			' 企業CD
	agstrSql = agstrSql & aglngSiiresakiCd & ",'"					' 仕入先CD
	agstrSql = agstrSql & agstrNouhinbiF & "','"
	agstrSql = agstrSql & agstrNouhinbiT & "'," & agintHyoujiList
	agstrSql = agstrSql & "," & aglngTenpoCd						' 店舗CD
	agstrSql = agstrSql & "," & CLng(Session("WK_ComType"))			' 店舗区分
	agstrSql = agstrSql & "," & Session("wk_ComCD")       			' 企業CD
	agstrSql = agstrSql & "," & agintKingaku            			' 金額
	agstrSql = agstrSql & ",'" & Request("hidProcID") & "'" 		' プログラムID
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
		'エラーログ
		call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】:" & agstrSql, "Error", Request("hidProcID"))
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
'*  版数　　　: 002
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/13 Ver 001 版数を001とする  by 林田
'*  　　　　　: 2003/03/24 Ver 002 月度違いデータの赤字表示機能の説明追加　by toho大森
'*			  : Rev 14.4.22 仕入訂正(新OR旧)画面起動判断処理追加 by 西野
'************************************************************************
	'HTML作成
	Dim apintIdx
	%>
	
	<BODY onload="jfCommandRedraw();" onUnload="asWindowChk();">

	<!--ボタン・件数部-->
	<TABLE ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="100%">
	<FORM action="meisai.asp" method="post" name="frmBtnData" target="fraMeisai">
		<TR>

			<TD align="left">
		<% '700px→100%→1000px(左寄せ) %>
		<TABLE BORDER="0" CELLSPACING="0" CELLPADDING="0" width="1000px" height="20px">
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
					onclick="asDisable(true);frmData.hidKensakuHoukou.value = 2;frmData.submit();">
				</TD>
	<%	
	end select
	%>
				<% '30→20 %>
				<TD width="20%" align="center">
					<TABLE width="200px" BORDER="1" CELLSPACING="0" CELLPADDING="0"
						   bordercolor		=<% = BUYING_TABLE_BORDERCOLOR %> 
						   bordercolordark	=<% = BUYING_TABLE_BORDERCOLORDARK %> 
						   bordercolorlight	=<% = BUYING_TABLE_BORDERCOLORLIGHT %>>
							<TR>		
							<TD NOWRAP ALIGN="center" bgcolor=<% = BUYING_TABLE_TITLE %> height="21px">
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
				onclick="asDisable(true);frmData.hidKensakuHoukou.value = 1;frmData.submit();">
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
						<td width="40%">買掛月度違い</td>
					</tr></table>
				</TD>
			</TR>
		</TABLE>			
	<%
	
	call asKekkaTbl	
	
	%>

	</TD>
	</TR>
	</FORM>
		<FORM action="meisai.asp" method="post" name="frmData" target="fraMeisai">
			<INPUT type="hidden" name="hidKensakuHoukou" value=1>
			<INPUT type="hidden" name="hidRcdNumber" value="<% = agintRcdNum %>">
			<INPUT type="hidden" name="hidTotalData" value="<% = aglngTotalData %>">
			<INPUT type="hidden" name="hidHyoujiKensu" value="<% = agintHyoujiKensu %>">
			<INPUT type="hidden" name="hidNouhinbiF" value="<% = agstrNouhinbiF %>">
			<INPUT type="hidden" name="hidNouhinbiT" value="<% = agstrNouhinbiT %>">
			<INPUT type="hidden" name="hidSiiresakiCd" value="<% = aglngSiiresakiCd %>">
			<INPUT type="hidden" name="hidHyoujiList" value="<% = agintHyoujiList %>">
			<INPUT type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
			<input type="hidden" name="hidKigyoCd" value="<%=Request("hidKigyoCd")%>">
			<input type="hidden" name="hidTenpoFlg" value="<%=Request("hidTenpoFlg")%>">
			<input type="hidden" name="hidProcID" value="<%=Request("hidProcID")%>">
			<input type="hidden" name="hidFCKbunFlg" value="<%=Request("hidFCKbunFlg")%>">
			<input type="hidden" name="selKigyo" value="<%=Request("selKigyo")%>">
			<input type="hidden" name="radKingakuHyojiKubn" value="<%=Request("radKingakuHyojiKubn")%>">
		</FORM>
		
		<form action ="../gkf130/default.asp" method="post" name="frmMeisai" target="sub" onsubmit="return false">
			<INPUT type="hidden" name="hdnSiireCD">			
			<INPUT type="hidden" name="hdnTenpoCD">			
			<INPUT type="hidden" name="hdnNouhinbi">			
			<INPUT type="hidden" name="hdnDenpyoNo">			
			<INPUT type="hidden" name="hdnSai">
			<INPUT type="hidden" name="hidProcID">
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
'*  版数　　　: 002
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: apintKensakuHoukou : 検索方向	
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/13 Ver 001 版数を001とする  by 林田
'*  　　　　　: 2003/03/25 Ver 002 精算仕入日の表示機能修正　by toho大森
'*			  : Rev 14.4.22 仕入訂正(新OR旧)画面起動判断処理追加 by 西野
'*			  : Rev 19.5.08 軽減税率対応(s-57)のため処理を追加  by 小川
'*              明細表示の欄に新規項目の追加および新旧レイアウトの分岐を追加
'************************************************************************
	Dim apintCounter	'ループカウンタ
	Dim xBgColor
	%>
	<table WIDTH="940px" height="30px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
									bordercolor=<% = BUYING_TABLE_BORDERCOLOR %> 
									bordercolordark=<% = BUYING_TABLE_BORDERCOLORDARK %> 
									bordercolorlight=<% = BUYING_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td noWrap width="70px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">精算仕入日</font>
			</td>
			<td noWrap width="70px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">仕入日</font>
			</td>
			<td noWrap width="40px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">店舗<br>コード</font>
			</td>
			<td noWrap width="150px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">店舗名</font>
			</td>
			<td noWrap width="170px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">仕入先</font>
			</td>
			<td noWrap width="70px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">伝票番号</font>
			</td>
            
            <% if agintOldFlg = 1 Then %>
            
			    <td noWrap width="70px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">出荷金額</font>
			    </td>
			    <td noWrap width="70px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">買掛金額</font>
			    </td>
			    <td noWrap width="70px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">差異金額</font>
			    </td>

            <% else %>

			    <td noWrap width="90px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %>         
											    ALIGN="center"><font color="white">出荷税抜金額</font>
			    </td>
                <td noWrap width="90px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %>         
											    ALIGN="center"><font color="white">出荷消費税</font>
			    </td>
			    <td noWrap width="90px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %>         
											    ALIGN="center"><font color="white">買掛税抜金額</font>
			    </td>
                <td noWrap width="90px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %>         
											    ALIGN="center"><font color="white">買掛消費税</font>
			    </td>
			    <td noWrap width="90px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %>         
											    ALIGN="center"><font color="white">差異税抜金額</font>
			    </td>
                <td noWrap width="90px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %>         
											    ALIGN="center"><font color="white">差異消費税</font>
			    </td>

            <% end if %>

			    <td noWrap width="90px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">差異金額累計</font>
			    </td>
			    <td noWrap width="70px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											    ALIGN="center"><font color="white">仕入先<br>伝票番号</font>
			    </td>
			<% if Request("hidProcID") = "GKF122" then %>
				<td noWrap width="170px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
												ALIGN="center"><font color="white">企業名</font>
				</td>
			<% end if %>
		</tr>
<%

		for apintCounter = 0 to ubound(agstrTblData,2)
			xBgColor = BUYING_TABLE_FIELD
			if isNull(agstrTblData(11,apintCounter)) then 
			'未検品
				xBgColor = CON_COLOR_NOKENPIN
			end if
			if isNull(agstrTblData(12,apintCounter)) then 
			'未出荷
				xBgColor = CON_COLOR_NOSYUKKA
			end if

			'買掛月度に差異があるデータの精算仕入日を赤字表示する
			if agstrTblData(14,apintCounter) = 1 then 
				agstrFontColor = CON_COLOR_GETUDOSAI
			else
				agstrFontColor = "Black"
			end if
			
%>
			<tr height="15px">
<%					'精算仕入日がNULLの場合、売上日を表示する
				if isNull(agstrTblData(13,apintCounter)) then %> 
					<td noWrap  bgcolor=<% = xBgColor %> 
									ALIGN="left"><FONT color=<% = agstrFontColor %>>
									<%= cfSetSpace(agstrTblData(0,apintCounter)) %></FONT>
					</td>
<%					else %> 
					<td noWrap  bgcolor=<% = xBgColor %> 
									ALIGN="left"><FONT color=<% = agstrFontColor %>>
									<%= cfSetSpace(agstrTblData(13,apintCounter)) %></FONT>
					</td>
<%					end if %> 
					
				<td noWrap  bgcolor=<% = xBgColor %> 
									ALIGN="left"><%= cfSetSpace(agstrTblData(10,apintCounter)) %>
				</td>
							
				<td noWrap bgcolor=<% = xBgColor %> 
									ALIGN="right"><%= cfSetSpace(agstrTblData(1,apintCounter)) %>
				</td>
							
				<td noWrap bgcolor=<% = xBgColor %> 
									ALIGN="left"><%= cfSetSpace(agstrTblData(2,apintCounter)) %>
				</td>
				<td noWrap bgcolor=<% = xBgColor %> 
									ALIGN="left"><%= cfSetSpace(agstrTblData(8,apintCounter)) %>
				</td>							
				<td noWrap bgcolor=<% = xBgColor %> 
									ALIGN="right">
<%					'売上日も買掛明細画面へPOSTする－月度JOIN条件が無い売上日(17番目)・精算仕入日(18番目)を使用
                '→企業コード(20)・伝票番号(4)・店舗コード(2)・仕入先コード(10)・金額表示(本部・店舗)を渡す                                                                         %>
					<a href="JavaScript:asOpenWin('<%=agstrTblData(3,apintCounter)%>',
												'<%=agstrTblData(19,apintCounter)%>',
												'<%=agstrTblData(1,apintCounter)%>',
												'<%=agstrTblData(9,apintCounter)%>',
												'<%=agintKingaku%>',
												'<%=Request("hidProcID")%>',
                                                '<%=agstrTblData(16,apintCounter)%>',
                                                '<%=agstrTblData(17,apintCounter)%>');"><%= agstrTblData(3,apintCounter) %></a>
				</td>
						
                <% if agintOldFlg = 1 Then %>
	
					<td noWrap bgcolor=<% = xBgColor %> 
										ALIGN="right">
										<%= FormatNumber(cfSetZero(agstrCalc(3,apintCounter)),0) %>
					</td>
							
					<td noWrap bgcolor=<% = xBgColor %> 
										ALIGN="right">
										<%= FormatNumber(cfSetZero(agstrCalc(0,apintCounter)),0) %>
					</td>
							
					<td noWrap bgcolor=<% = xBgColor %> 
										ALIGN="right">
										<%= FormatNumber(cfSetZero(agstrCalc(1,apintCounter)),0) %>
					</td>

                <% else %>

                    <!--出荷税抜金額-->
					<td noWrap bgcolor=<% = xBgColor %> 
										ALIGN="right">
                                        <%= FormatNumber(cfSetZero(agstrTblData(20,apintCounter)),0) %>
					</td>

                    <!--出荷消費税-->
					<td noWrap bgcolor=<% = xBgColor %> 
										ALIGN="right">
                                        <%= FormatNumber(cfSetZero(agstrTblData(21,apintCounter)),0) %>
					</td>

                    <!--買掛税抜金額-->
					<td noWrap bgcolor=<% = xBgColor %> 
										ALIGN="right">
                                        <%= FormatNumber(cfSetZero(agstrTblData(22,apintCounter)),0) %>
					</td>

                    <!--買掛消費税-->
					<td noWrap bgcolor=<% = xBgColor %> 
										ALIGN="right">
                                        <%= FormatNumber(cfSetZero(agstrTblData(23,apintCounter)),0) %>
					</td>

                    <!--差異税抜金額-->
					<td noWrap bgcolor=<% = xBgColor %> 
										ALIGN="right">
                                        <%= FormatNumber(cfSetZero(agstrTblData(24,apintCounter)),0) %>
					</td>

                    <!--差異消費税-->
					<td noWrap bgcolor=<% = xBgColor %>
										ALIGN="right">
                                        <%= FormatNumber(cfSetZero(agstrTblData(25,apintCounter)),0) %>
                    </td>

                <% end if %>

				<td noWrap bgcolor=<% = xBgColor %> 
									ALIGN="right">
									<%= FormatNumber(cfSetZero(agstrCalc(2,apintCounter)),0) %>
				</td>

				<td noWrap bgcolor=<% = xBgColor %> 
									ALIGN="right">
									<%= cfSetSpace(agstrTblData(7,apintCounter)) %>
				</td>

				<% if Request("hidProcID") = "GKF122" then %>
					<td noWrap bgcolor=<% = xBgColor %> 
										ALIGN="left"><%= cfSetSpace(agstrTblData(18,apintCounter)) %>
					</td>
				<% end if %>

			</tr>
<%
		next

%>
<!--ﾒﾆｭｰ画面に戻る-->
<form action="../../menu/default.asp?hidMenuType=<%= Session("WK_ComType")%>" method="POST" name="frmMenu" target="_parent">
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
'*  更新履歴　: 2001/04/13 Ver 001 版数を001とする  by 林田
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
'*  更新履歴　: 2001/04/13 Ver 001 版数を001とする  by 林田
'*			  : Rev 19.5.8 No.18_015 軽減税率対応(s-57) by 藤本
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
			    aplngKeisanWK = CLng(objRS(22)) + CLng(objRS(23))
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
			    aplngKeisanWK = CLng(objRS(20)) + CLng(objRS(21))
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
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/13 Ver 001 版数を001とする  by 林田
'*			  : Rev 19.5.08 軽減税率対応(s-57)のため処理を追加 by 小川
'************************************************************************
	Dim apintCounter	'ループカウンタ
	Dim aplngKeisanWK	'計算用ワーク
	Dim aplngKeisanWK2	'計算用ワーク

	redim agstrCalc(3,ubound(agstrTblData,2))

	for apintCounter = 0 to ubound(agstrTblData,2)
			
		'新旧レイアウト計算
        if agintOldFlg = 1 then
            '旧レイアウト (伝票合計金額)
		    aplngKeisanWK = cfSetZero(agstrTblData(5,apintCounter))
		    aplngKeisanWK2 = cfSetZero(agstrTblData(4,apintCounter))
        else
            '新レイアウト (買掛税抜金額+買掛消費税)
		    aplngKeisanWK = cfSetZero(Clng(agstrTblData(22,apintCounter)) + Clng(agstrTblData(23,apintCounter)))
            '新レイアウト (出荷税抜金額+出荷消費税)
		    aplngKeisanWK2 = cfSetZero(Clng(agstrTblData(20,apintCounter)) + Clng(agstrTblData(21,apintCounter)))
        end if

		if agstrTblData(6,apintCounter)         = "1" then
			agstrCalc(0,apintCounter)           = Clng(aplngKeisanWK) * (-1)
			agstrCalc(3,apintCounter)           = Clng(aplngKeisanWK2) * (-1)
            agstrTblData(22,apintCounter)       = Clng(agstrTblData(22,apintCounter)) * (-1)
            agstrTblData(23,apintCounter)       = Clng(agstrTblData(23,apintCounter)) * (-1)
            agstrTblData(20,apintCounter)       = Clng(agstrTblData(20,apintCounter)) * (-1)
            agstrTblData(21,apintCounter)       = Clng(agstrTblData(21,apintCounter)) * (-1)
            agstrTblData(24,apintCounter)       = Clng(agstrTblData(24,apintCounter)) * (-1)
            agstrTblData(25,apintCounter)       = Clng(agstrTblData(25,apintCounter)) * (-1)
		else
			agstrCalc(0,apintCounter)          = Clng(aplngKeisanWK)
			agstrCalc(3,apintCounter)          = Clng(aplngKeisanWK2)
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
