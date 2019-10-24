	<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/08/30 Ver 001 版数を001とする  by 樋野
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim agstrTblData()				'検索結果データ
	Dim aglngTotalData				'検索データ総数
	Dim agintRcdNum					'レコードナンバー
	Dim agstrShimeYM				'画面入力・締年月
	Dim agstrSyonin					'画面入力・承認
	Dim aglngKigyoCd				'企業CD
	Dim aglngSiiresakiCd			'仕入先CD
	Dim agblnResultFlg				'結果ﾌﾗｸﾞ
	Dim xJdkFlg						'更新データ有無
	Dim xCheckBox

	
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


//全行チェック
function afSentakuChecked(apFlg,apRecCnt)
{
	var apIdx = 0;
	while (apIdx <= apRecCnt){
		if (document.frmKousin.elements["hidBox" + apIdx].value=="1"){
			if (apFlg == 0){
				document.frmKousin.elements["chkSentaku" + apIdx].checked = true;
				document.frmKousin.elements["hidSentaku" + apIdx].value="checked";
			}else{
				document.frmKousin.elements["chkSentaku" + apIdx].checked = false;
				document.frmKousin.elements["hidSentaku" + apIdx].value="";
			}	
		}	
		apIdx++;
	}
	return true;
}


//検索ボタン活性化
function jfCommandRedraw()
{
	parent.fraCommand.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.imgKensaku.disabled=false;
}

//更新ボタン押下時のメッセージ
function afUpdateMsg(aplngRowCnt)
{

	var aplngIdx;
	var apintFlg;
	var xyz;

	apintFlg = 0;
	for (var i = 0;i<aplngRowCnt+1;i++){
		if (document.frmKousin.elements["hidSentaku"+i].value=="checked"){
			apintFlg = ++apintFlg;
		}
	}
	
	//チェックされていたら更新する
	if (apintFlg!=0){
		if (confirm("更新しますか？")==false){
			ajDisable(false);
			return false;
		}
	}else{
		alert("明細を選択してください");
		ajDisable(false);
		return false;
	}

	frmKousin.hidUpFlg.value=2;
	frmKousin.submit();
	return true;
}


//window close
function asWindowCls()
{

	parent.fraCommand.asWindowChk();

}

//-->
</script>

<%
	'メイン
	call asMain
	
sub asMain()


	call csChkChgVal("document.frmKousin.chkSentaku")
	
	'セッションチェック
	if not cfSessionChk then exit sub


	'変数にセット
	call asDataSet

	'承認ボタン押下時
	if Request("hidUpFlg") = "2" then
		'①データ更新
		if Not(afUpdate) then exit sub
		'②更新終了のHTML表示
		call asErrorHTML(1)
	else
		'明細表示
		call asMeisaiHTML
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
'*  更新履歴　: 2010/08/30 Ver 001 版数を001とする  by 樋野
'************************************************************************
	

	'引継締年月
	if (Request("Shime_Month") < 10) then
		agstrShimeYM = Request("Shime_Year") & "/" & "0" & Request("Shime_Month")
	else
		agstrShimeYM = Request("Shime_Year") & "/" & Request("Shime_Month")
	end if
	
	'引継承認
	agstrSyonin = CStr(Request("rdoSyonin"))	
	
	'企業コード
	'セッションより
	aglngKigyoCd = Session("wk_ComCD")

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
'*  更新履歴　: 2010/08/30 Ver 001 版数を001とする  by 樋野
'************************************************************************
	Dim agstrSql 
	Dim apstrWhere
	
	
	'SQL文作成
	xStr = xStr & "SELECT "
	xStr = xStr & " M_企業.企業CD,"
	xStr = xStr & " M_企業.企業略称,"
	xStr = xStr & " M_企業仕入先.仕入先CD,"
	xStr = xStr & " S_買掛仮締F.当月仕入高,"
	xStr = xStr & " S_買掛仮締F.当月仕入外税対象金額,"
	xStr = xStr & " S_買掛仮締F.当月仕入消費税高,"
	xStr = xStr & " S_買掛仮締F.当月仕入高 +  S_買掛仮締F.当月仕入消費税高 AS 税込仕入金額,"
	xStr = xStr & " RIGHT(LEFT(S_買掛仮締F.仮締処理日時,16),11) AS 仮締日時,"
	xStr = xStr & " RIGHT(LEFT(S_買掛仮締F.仮締承認日時,16),11) AS 承認日時,"
	xStr = xStr & " S_買掛仮締F.仮締承認ﾌﾗｸﾞ,"
	xStr = xStr & " S_買掛仮締F.買掛締年月日,"
	xStr = xStr & " M_企業仕入先.締日,"
	xStr = xStr & " ISNULL(M_企業仕入先.買掛締承認区分,0) AS 買掛締承認区分 ,"
	xStr = xStr & "0 AS 更新判定ﾌﾗｸﾞ , "
	xStr = xStr & "0 AS 背景色 "  
	xStr = xStr & "FROM M_企業仕入先 "
	xStr = xStr & " INNER JOIN M_企業 "
	xStr = xStr & "        ON M_企業.企業CD = M_企業仕入先.企業CD "
	select case agstrSyonin
	case  0		'未承認
		xStr = xStr & " INNER  JOIN S_買掛仮締F "		
	case  1		'承認済み
		xStr = xStr & " INNER  JOIN S_買掛仮締F "	
	case  2		'全て
		xStr = xStr & " LEFT  JOIN S_買掛仮締F "
	end select	
	xStr = xStr & "		   ON M_企業仕入先.企業CD   = S_買掛仮締F.企業CD AND "
	xStr = xStr & "			  M_企業仕入先.仕入先CD = S_買掛仮締F.仕入先CD AND "
	xStr = xStr & " (S_買掛仮締F.買掛締年月日=('" & agstrShimeYM & "/' + RIGHT(('00' + CONVERT(varchar(2),M_企業仕入先.締日)),2))) "
	select case agstrSyonin
	case  0		'未承認
		xStr = xStr & "    AND S_買掛仮締F.仮締承認ﾌﾗｸﾞ = 0 "		
	case  1		'承認済み
		xStr = xStr & "    AND S_買掛仮締F.仮締承認ﾌﾗｸﾞ = 1 "	
	case  2		'全て
	end select	
	xStr = xStr & "WHERE M_企業仕入先.仕入先CD = " & aglngKigyoCd & " "
	if agstrSyonin <> 2 then
		xStr = xStr & " AND 買掛締承認区分 = 1 "
	end if 

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTblData,True)
	select case agblnResultFlg
	case SQL_SUCCESS
		call asUpdHantei
		call asEditHTML
	case SQL_DATA_NONE
	'データ無し処理
		call asErrorHTML(SQL_DATA_NONE)
		exit sub
	case SQL_NG
	'エラー
		'エラー時、ログ出力
		call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gkf220")
		call asErrorHTML(SQL_NG)
		exit sub
	end select	
		
End sub
%>

<%
Sub asUpdHantei()
'************************************************************************
'*  関数名　　: Sub asUpdHantei() 
'*  版数　　　: 002
'*  機能概要　: 更新データ判定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/30 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim aplngIdx	'ループカウンタ
	
	xJdkFlg = 0
	for aplngIdx = 0 to ubound(agstrTblData,2)
		'条件設定

		select case agstrTblData(12,aplngIdx)				'買掛締承認区分
		case "0"	'無
			agstrTblData(14,aplngIdx) = 1					'背景色=薄緑	
		case "1"	'有り(承認有り)
			if isNull(agstrTblData(9,aplngIdx)) then		
				agstrTblData(14,aplngIdx) = 2				'背景色=ｸﾞﾚｰ
			else
				if agstrTblData(9,aplngIdx) = "0"	then	'未承認
					xJdkFlg = 1								'ﾁｪｯｸﾎﾞｯｸｽ表示
					agstrTblData(13,aplngIdx) = 1			'更新可
				else										'未承認以外	
					agstrTblData(13,aplngIdx) = 2			'"済"表示
					agstrTblData(14,aplngIdx) = 3			'背景色=水色			
				end if
			end if
		case "2"	'有り(承認無し)
		end select
	next

%>

<%
end sub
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
'*  更新履歴　: 2010/08/30 Ver 001 版数を001とする  by 樋野
'************************************************************************
	'HTML作成
	Dim apintIdx
	Dim apChkFlg		'選択可能フラグ
	Dim apstrChk		'「Disabled」か、またはクリック時の関数呼び出し文
	Dim apstrUNChk		'「Disabled」か、またはクリック時の関数呼び出し文
	
	
	if xJdkFlg = 0 then			'更新可能データ無し	
		xCheckBox = "disabled"	
	else						'更新可能データ有り		
		xCheckBox = ""			
		apstrChk   = "onclick='afSentakuChecked(0," & ubound(agstrTblData,2) & ");'"
		apstrUNChk = "onclick='afSentakuChecked(1," & ubound(agstrTblData,2) & ");'"
	end if
	
	%>
	
	<BODY onload="jfCommandRedraw();" onUnload="asWindowCls();">

	<!--ボタン・件数部-->
	<TABLE ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="700px">
	<FORM action="meisai.asp" method="post" name="frmKousin" target="fraMeisai" >
		<TR>
<%			if xJdkFlg = 0 then %>			
				<td width="240px" align="center">
					<td noWrap ALIGN="Right">		
						<input type="button" value="全件選択" name="btnChecked_All" style="WIDTH: 90px" disabled>
					</td>
					<td width="10px"></td>
					<td noWrap ALIGN="Left">
						<input type="button" value="全件選択解除" name="btnChecked_None" style="WIDTH: 90px" disabled> 
					</td>
				</td>
<%			else				%>
				<td width="240px" align="center">
					<td noWrap ALIGN="Right">		
						<input type="button" value="全件選択" name="btnChecked_All" style="WIDTH: 90px" <%=apstrChk%>>
					</td>
					<td width="10px"></td>
					<td noWrap ALIGN="Left">
						<input type="button" value="全件選択解除" name="btnChecked_None" style="WIDTH: 90px" <%=apstrUNChk%>> 
					</td>
				</td>
<%			end if				%>

			<td width="100px"></td>
			<td width="120px" align="left">
				<table width="120px" height="20px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
					<tr>
						<tr>
							<td bgcolor="<%="PaleGreen"%>" width="25px">&nbsp;</td>						
							<td width="100px">仮締め処理無し</td>
						</tr>
						<tr>
							<td bgcolor="<%=CON_COLOR_NOKENPIN%>" width="25px">&nbsp;</td>
							<td width="100px">仮締め未処理</td>
						</tr>
					</tr>
				</table>
			</td>
			<td width="20px"></td>
			<td width="50px" align="right">
				<input type="button" value="承認" name="btnUp" style="WIDTH: 75px" onclick="afUpdateMsg(<%=ubound(agstrTblData,2)%>);" <%=xCheckBox%>>
			</TD>
		</TR>
	</TABLE>			
	<%
	
	call asKekkaTbl	
	
	%>

	</TD>
	</TR>
	</FORM>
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
'*  更新履歴　: 2010/08/30 Ver 001 版数を001とする  by 樋野
'************************************************************************
	Dim aplngIdx	'ループカウンタ
	Dim xBgColor
	Dim apintCheck
	Dim xPhaseHtml
	Dim xJdkFlg

	%>
	<table WIDTH="670px" height="30px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
									bordercolor=<% = BUYING_TABLE_BORDERCOLOR %> 
									bordercolordark=<% = BUYING_TABLE_BORDERCOLORDARK %> 
									bordercolorlight=<% = BUYING_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td noWrap width="40px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">選択</font>
			</td>
			<td noWrap width="170px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">企業名</font>
			</td>
			<td noWrap width="100px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">仕入金額</font>
			</td>
			<td noWrap width="100px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">外税対象金額</font>
			</td>
			<td noWrap width="100px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">外税消費税金額</font>
			</td>
			<td noWrap width="100px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">税込仕入金額</font>
			</td>
			<td noWrap width="80px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">仮締日時</font>
			</td>
			<td noWrap width="80px" height="26px" bgcolor=<% = BUYING_TABLE_TITLE %> 
											ALIGN="center"><font color="white">承認日時</font>
			</td>
		</tr>
<%

		for aplngIdx = 0 to ubound(agstrTblData,2)

			'条件設定
			if  ubound(agstrTblData,2)=0 then 
				xPhaseHtml=""
			else
				xPhaseHtml="[" & aplngIdx & "]"
			end if

			apintCheck = 0
			xBgColor = BUYING_TABLE_FIELD
			select case agstrTblData(14,aplngIdx)	'背景色
			case "0"	'無
			case "1"	'有り(承認有り)
				xBgColor = "PaleGreen"
			case "2"
				xBgColor = CON_COLOR_NOKENPIN
			case "3"
				xBgColor = "SkyBlue"
			end select

 
%>
			<tr height="20px">
				<%'選択%>
				<td noWrap width="40px" bgcolor=<% = xBgColor %> ALIGN="center">
<%				select case agstrTblData(13,aplngIdx) %>
<%				case 0	'ﾁｪｯｸﾎﾞｯｸｽ非表示 %>
					<INPUT type="hidden" name="hidSentaku<%=aplngIdx%>" value="">
					<INPUT type="hidden" name="hidBox<%=aplngIdx%>" value="">
<%				case 1	'ﾁｪｯｸﾎﾞｯｸｽ表示 %>
					<input type="checkbox" name="chkSentaku<%=aplngIdx%>" value="<% = agstrTblData(0,aplngIdx) %>" checked
					onclick="if (this.checked){frmKousin.hidSentaku<%=aplngIdx%>.value='checked'}else{frmKousin.hidSentaku<%=aplngIdx%>.value=''}">
					<INPUT type="hidden" name="hidSentaku<%=aplngIdx%>" value="checked">
					<INPUT type="hidden" name="hidBox<%=aplngIdx%>" value="1">
<%				case 2	'"済"表示	%> 
					済
					<INPUT type="hidden" name="hidSentaku<%=aplngIdx%>" value="">
					<INPUT type="hidden" name="hidBox<%=aplngIdx%>" value="">
<%				end select %>
				</td>
				<%'企業名%>
					<td noWrap width="170px" bgcolor=<% = xBgColor %> ALIGN="left">
						<font id="fntKigyoNM"><%= cfSetSpace(agstrTblData(1,aplngIdx)) %></font>
						<input type="hidden" name="hidKigyoNM" value="<%= cfSetSpace(agstrTblData(1,aplngIdx))%>">
					</td>
				<%'仕入金額%>		
					<% if isnull(agstrTblData(3,aplngIdx)) then	%>
						<td noWrap  bgcolor=<% = xBgColor %> 
										ALIGN="right"><%= cfSetSpace(agstrTblData(4,aplngIdx)) %>
						</td>
					<% else	%>
						<td noWrap  bgcolor=<% = xBgColor %> 
										ALIGN="right"><%= FormatNumber(agstrTblData(3,aplngIdx),0) %>
						</td>
					<% end if	%>	
				<%'外税対象金額%>
					<% if isnull(agstrTblData(4,aplngIdx)) then	%>
						<td noWrap  bgcolor=<% = xBgColor %> 
										ALIGN="right"><%= cfSetSpace(agstrTblData(4,aplngIdx)) %>
						</td>					
					<% else	%>
						<td noWrap  bgcolor=<% = xBgColor %> 
										ALIGN="right"><%= FormatNumber(agstrTblData(4,aplngIdx),0) %>
						</td>					
					<% end if			%>	
				<%'外税消費税金額%>
					<% if isnull(agstrTblData(5,aplngIdx)) then	%>
						<td noWrap  bgcolor=<% = xBgColor %> 
										ALIGN="right"><%= cfSetSpace(agstrTblData(5,aplngIdx)) %>
						</td>					
					<% else	%>
						<td noWrap  bgcolor=<% = xBgColor %> 
										ALIGN="right"><%= FormatNumber(agstrTblData(5,aplngIdx),0) %>
						</td>					
					<% end if	%>	
				<%'税込仕入金額%>
					<% if isnull(agstrTblData(6,aplngIdx)) then	%>
						<td noWrap  bgcolor=<% = xBgColor %> 
										ALIGN="right"><%= cfSetSpace(agstrTblData(6,aplngIdx)) %>
						</td>					
					<% else	%>
						<td noWrap  bgcolor=<% = xBgColor %> 
										ALIGN="right"><%= FormatNumber(agstrTblData(6,aplngIdx),0) %>
						</td>					
					<% end if	%>	
				<%'仮締日時%>			
					<td noWrap bgcolor=<% = xBgColor %> 
										ALIGN="center"><%= cfSetSpace(agstrTblData(7,aplngIdx)) %>
					</td>
				<%'承認日時%>
					<td noWrap bgcolor=<% = xBgColor %> 
										ALIGN="center"><%= cfSetSpace(agstrTblData(8,aplngIdx)) %>
					</td>
			
			</tr>

			<INPUT type="hidden" name="hidKigyoCdT"  value=<%= agstrTblData(0,aplngIdx) %>>
			<INPUT type="hidden" name="hidSiireCdT"  value=<%= agstrTblData(2,aplngIdx) %>>
			<INPUT type="hidden" name="hidShimeYmdT" value=<%= agstrTblData(10,aplngIdx) %>>

<%
		next
%>
		<input type="hidden" name="hidUpFlg">
		<input type="hidden" name="hidTotalCnt" value=<%= aglngTotalData %>>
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
Sub asErrorHTML(pNum)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: pNum エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/30 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xMsg		'エラーメッセージ

	'HTML作成
	select case pNum
	case 1
		xMsg = "正常に更新しました"
	case SQL_DATA_NONE 
		xMsg = "対象データがありませんでした"
	case else
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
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

<%
function afUpdate()
'************************************************************************
'*  関数名　　: function afUpdate()
'*  版数　　　: 001
'*  機能概要　: 更新処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2010/08/30 Ver 001 版数を001とする  by 樋野
'************************************************************************
Dim xUpdKigyoCd		'企業CD
Dim xUpdSiireCD		'仕入CD
Dim xUpdShimeYmd	'締年月日
Dim xUpdCheck		'更新対象ﾁｪｯｸ

Dim xIdx			'Index
Dim xTemp
Dim xSysDate
Dim xSql
Dim xCnt
Dim xLineCnt
Dim xErr
Dim xErrDescription

Dim xValDataCnt		'画面表示データ件数
Dim xValKigyoCd		'企業cd
Dim xValSiireCd		'仕入先cd
Dim xValShimeYmd	'締年月日
Dim xValUpdCheck	'更新対象ﾁｪｯｸ

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	afUpdate=false
	
	'DB接続
	if Not cfConnectDatabase then exit function
	
	xSysDate=Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
		
	xValKigyoCd  = Split(Request("hidKigyoCdT"),",")	'企業CD
	xValSiireCd  = Split(Request("hidSiireCdT"),",")	'仕入先CD
	xValShimeYmd = Split(Request("hidShimeYmdT"),",")	'締年月日
	
	xLineCnt=ubound(xValKigyoCd)	
	
	objConn.BeginTrans

	for xIdx=0 to xLineCnt	

		xUpdKigyoCd  = Trim(xValKigyoCd(xIdx))
		xUpdSiireCD  = Trim(xValSiireCd(xIdx))
		xUpdShimeYmd = Trim(xValShimeYmd(xIdx))
		
		xUpdCheck = Request("hidSentaku" & xIdx)		'選択有無

		if xUpdCheck<>"" then
		'登録.更新
	
			xCnt=0
			
			xSql = "UPDATE S_買掛仮締F SET"
			xSql = xSql & " S_買掛仮締F.仮締承認ﾌﾗｸﾞ=" & 1
			xSql = xSql & ",S_買掛仮締F.仮締承認日時='" & xSysDate & "' "
			xSql = xSql & " WHERE S_買掛仮締F.企業CD=" & xUpdKigyoCd
			xSql = xSql & " AND   S_買掛仮締F.仕入先CD=" & xUpdSiireCD
			xSql = xSql & " AND   S_買掛仮締F.買掛締年月日='" & xUpdShimeYmd & "'"

			objConn.execute xSql,xCnt
			if err<>0 then
				xErr=err.number
				xErrDescription=ERR.DESCRIPTION
				call csOutputLogTxt(xErr, "afUpdate(meisai.asp)" &xErrDescription, "Error","gkf220")
				'ｴﾗｰﾛｸﾞ
				Call csInsLog(0,xSql,0,xErr,xErrDescription,FALSE)
				objConn.RollbackTrans
				call asErrorHTML(SQL_NG)
				exit function
			end if
		end if

	next
	
	objConn.CommitTrans

	'DB接続解除
	call cfCloseDatabase

	afUpdate=true
	
end function

%>

<SCRIPT language="JavaScript">
<!--
function ajDisable(bMode)
{
	frmKousin.btnChecked_All.disabled = bMode;
	frmKousin.btnChecked_None.disabled = bMode;
	frmKousin.btnUp.disabled = bMode;
	
}
//-->
</SCRIPT>
