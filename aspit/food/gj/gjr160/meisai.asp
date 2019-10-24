<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@   : meisai.asp
'*  ?X?V???d?@?@?@ : 001
'*  ?@?\?T?v?@?@?@ : ????~?a?E?d?\?|
'*  ?o?l?@?@?@?@?@ :
'*  ?X?V???d?@?@?@ : 2006/01/26 Rev 6.1.28 ?V?K?i??E by Abe
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->	

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();


var Win;
//ｳｲﾝﾄﾞｳを閉じる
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
}

function afPreview()
{
		document.frmMeisai.action='crw.asp?hidPage='+ csGetCookie('hidPage') + '&hidDate=' + csGetCookie('hidDate') + '&hidTime=' + csGetCookie('hidTime');
		document.frmMeisai.target = "RptFrame";
		frmMeisai.submit();
}

function ajButtonOn(){
	parent.fraCommand.imgHakko.disabled=false;
	parent.fraCommand.imgHakko.src="images/hakko.gif";
	parent.fraCommand.imgSaihakko.disabled=false;
	parent.fraCommand.imgSaihakko.src="images/saihakko.gif";
}

-->
</script>
<%
	call csGetCookie
%>

</head>

<%
Dim agvalTblData()		'検索結果データ
Dim agintRcdNum			'レコードナンバー
Dim agintRcdCnt			'検索データ総数
Dim agintResultFlg      '検索結果フラグ
Dim agstrKensakuNm		'検索条件名称
Dim agstrSQL			'SQL文
Dim agintKensakuHoko	'検索方向
Dim agstrMeisaiData		'明細データ
	
Dim aglngGyoshaCd		'業者CD
Dim agstrShukkabiF		'出荷日FROM
Dim aglngKigyoCd		'企業CD
Dim agintGyoshaEigyoCd	'営業所CD
Dim aglngTenpoCd		'店舗CD

	'メイン
	call Main

	call csClsPGSTATUS()	'異常終了時対応

Sub Main()
'************************************************************************
'*  関数名　　: sub Main()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2006/01/26 Rev 6.1.28 新規作成 by Abe
'************************************************************************
	
	'セッションチェック
	if not cfSessionChk then exit sub

	apcntStatus=20
	call csSetPGSTATUS_H()
	
	aglngGyoshaCd = Request("hidGyoshaCd")				'業者コード
	agstrShukkabiF = cfFormatDate(Request("Taisho_Year"),Request("Taisho_Month"),Request("Taisho_Day"))
	aglngKigyoCd = Request("selKigyo")					'企業コード
	agintGyoshaEigyoCd  = Request("hidGyoshaEigyoCd")	'営業所CD
	aglngTenpoCd  = Request("selTenpo")					'店舗CD

	call csSetPGSTATUS_Bar(1)

	call afGetData
	
end sub
%>

<%
sub afGetData()
'************************************************************************
'*  関数名　　: sub afGetData()
'*  版数　　　: 001
'*  機能概要　: 企業食材マスタよりデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴  : 2006/01/26 Rev 6.1.28 新規作成 by Abe
'************************************************************************
Dim apintKigyoCdF
Dim apintKigyoCdT

Dim apintTenpoCdF
Dim apintTenpoCdT

	agintRcdCnt = 0
	
	'企業CD
	if (aglngKigyoCd="0") then
		apintKigyoCdF = 0
		apintKigyoCdT = 99999999
	else
		apintKigyoCdF = aglngKigyoCd
		apintKigyoCdT = aglngKigyoCd
	end if

	call csSetPGSTATUS_Bar(1)

	'店舗CD
	if (aglngTenpoCd = "NOSELECT") then
		apintTenpoCdF = 0
		apintTenpoCdT = 9999
	else
		apintTenpoCdF = aglngTenpoCd
		apintTenpoCdT = aglngTenpoCd
	end if

	call csSetPGSTATUS_Bar(1)

	agstrSQL = "select S_売上伝票HF.企業CD, M_企業.企業略称, S_売上伝票HF.企業伝票番号, "
	agstrSQL = agstrSQL & " S_売上伝票HF.店舗CD, M_店舗.店舗名称, S_売上伝票HF.部門CD, M_部門.部門名称, "
	agstrSQL = agstrSQL & " S_売上伝票HF.伝票合計金額 * case when S_売上伝票HF.伝票区分 = 1 then -1 else 1 end, "
	agstrSQL = agstrSQL & " S_売上伝票HF.売上日, S_売上伝票HF.伝票区分 "
	agstrSQL = agstrSQL & " from ((S_売上伝票HF left join M_企業 on "
	agstrSQL = agstrSQL & " S_売上伝票HF.企業CD = M_企業.企業CD) "
	agstrSQL = agstrSQL & " left join M_店舗 on "
	agstrSQL = agstrSQL & " (S_売上伝票HF.店舗CD = M_店舗.店舗CD) and (S_売上伝票HF.企業CD = M_店舗.企業CD)) "
	agstrSQL = agstrSQL & " left join M_部門 on "
	agstrSQL = agstrSQL & " (S_売上伝票HF.企業CD = M_部門.企業CD) and (S_売上伝票HF.店舗CD = M_部門.店舗CD) "
	agstrSQL = agstrSQL & " and (S_売上伝票HF.部門CD = M_部門.部門CD) "
	agstrSQL = agstrSQL & " where S_売上伝票HF.企業CD between " & apintKigyoCdF & " and " & apintKigyoCdT
	if (aglngTenpoCd = "NOSELECT") then
		agstrSQL = agstrSQL & " and S_売上伝票HF.店舗CD between " & apintTenpoCdF & " and " & apintTenpoCdT
	Else
		agstrSQL = agstrSQL & " and S_売上伝票HF.店舗CD in (" & apintTenpoCdF & ") "
	End If
	agstrSQL = agstrSQL & " and S_売上伝票HF.仕入先CD = " & aglngGyoshaCd
	agstrSQL = agstrSQL & " and S_売上伝票HF.仕入先営業所CD = " & agintGyoshaEigyoCd
	agstrSQL = agstrSQL & " and S_売上伝票HF.出荷日 = '" & agstrShukkabiF & "' "
	agstrSQL = agstrSQL & " and S_売上伝票HF.伝票発行区分 = 1 "
	agstrSQL = agstrSQL & " order by 売上日,S_売上伝票HF.企業CD,S_売上伝票HF.店舗CD,S_売上伝票HF.部門CD,企業伝票番号 "

	'検索データの取得
	agintResultFlg = cfMkArraySearchData(agstrSQL,agintRcdCnt,agvalTblData,true)

	call csSetPGSTATUS_F()

	select case agintResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asMsgHTML("検索データがありません","")
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asMsgHTML("ユーザによりデータが削除されています。","検索をやり直してください。")
	case SQL_NG
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)","")
	'HTML文作成
	case else
		call asEditHTML
	end select

end sub
%>


<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2006/01/26 Rev 6.1.28 新規作成 by Abe
'************************************************************************
Dim apintI
Dim apintCnt


	'HTML作成
	%>
	<body onload="ajButtonOn();" onUnload="asWindowChk();">

	<script language="JavaScript">
	function afSetCnt(){
		var apintCnt
		apintCnt = 0

		if (frmMeisai.chkSentaku.length == null) {
			if (frmMeisai.chkSentaku.checked == true) {
				apintCnt=1;
			}
		}else{
			for (var i = 0;i<=<%=ubound(agvalTblData,2)%>;i++){
				if (frmMeisai.chkSentaku[i].checked == true){
					apintCnt = apintCnt + 1
				}
			}		
		}
		
		if (apintCnt==0){
			alert("出力明細を選択してください")
			return false;
		}else{
			frmMeisai.hidMeisaiCnt.value = apintCnt
			if(apintCnt>300){
				alert("明細は300件以内で選択してください");
				return false;}

			parent.fraCommand.document.imgHakko.disabled=true;
			parent.fraCommand.document.imgHakko.src="images/hakko_disable.gif";
			parent.fraCommand.document.imgSaihakko.disabled=true;
			parent.fraCommand.document.imgSaihakko.src="images/saihakko_disable.gif";
			frmMeisai.btnUp(2).disabled=true;
			return true;
		}
	}		
	</script>
	

	<center>
	<form action="crw.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	
	<!--ボタン・件数部-->
	<table ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0" width="755">
		<tr>
			<td width="20%" align="center">
				<table BORDER="0" CELLSPACING="1" CELLPADDING="1">
					<tr>
					<td>
						<input type="button" value="全選択" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(true);">
					</td>
					<td>
						<input type="button" value="選択解除" name="btnUp" style="WIDTH: 75px" width="75" onclick="csChkChgVal(false);">
					</td>
					<td>
						<input type="button" value="プレビュー" name="btnUp" style="WIDTH: 75px" width="75" onclick="if(afSetCnt())asOpenRpt();">
					</td>

					</tr>
				</table>
					
			</td>
		</tr>
	</table>
	
	<!--見出し・明細部-->
	<table WIDTH="755px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
		<tr bgcolor="<% = REFER_TABLE_TITLE %>">
			<td width="35px" height="14px" align="center">
				<font color="white">出力</font>
			</td>
			<td width="60px" height="14px" align="center">
				<font color="white">伝票№</font>
			</td>
			<td width="35px" height="14px" align="center">
				<font color="white">区分</font>
			</td>
			<td width="40px" height="14px" align="center">
				<font color="white">売上日</font>
			</td>
			<td width="175px" height="14px" align="center">
				<font color="white">企業名</font>
			</td>
			<td width="175px" height="14px" align="center">
				<font color="white">店舗名</font>
			</td>
			<td width="165px" height="14px" align="center">
				<font color="white">部門名</font>
			</td>
			<td width="70px" height="14px" align="center">
				<font color="white">出荷金額</font>
			</td>			
		</tr>
		
		<%
		apintI = 0
		Do until apintI > ubound(agvalTblData,2)
			select case cstr(agvalTblData(9,apintI))
			case "1"
				agvalTblData(9,apintI)="返品"
			case "3"
				agvalTblData(9,apintI)="値引"
			case else
				agvalTblData(9,apintI)="　"
			end select
			%>
			<tr height="10px" bgcolor="<% = REFER_TABLE_FIELD %>">
				<!--出力-->
				<td width="35px" align="center">
					<input name="chkSentaku" type="checkbox" value="<% = right("00000000" & agvalTblData(0,apintI),8) & right("00000000" & agvalTblData(2,apintI),8) %>">
				</td>
				<!--伝票№-->
				<td width="60px" align="right"><%= agvalTblData(2,apintI) %></td>
				<!--伝票区分-->
				<td width="35px" align="center"><%= agvalTblData(9,apintI) %>
				<!--売上日-->
				<td width="40px" align="center"><%= right(agvalTblData(8,apintI),5) %></td>
				<!--企業名-->
				<td width="175px"><%= cfSetSpace(agvalTblData(1,apintI)) %></td>
				<!--店舗名-->
				<td width="175px"><%= cfSetSpace(agvalTblData(4,apintI)) %></td>
				<!--部門名-->
				<td width="165px"><%= cfSetSpace(agvalTblData(6,apintI)) %></td>
				<!--出荷金額-->
				<td width="70px" align="right"><%= formatnumber(agvalTblData(7,apintI),0) %></td>
			</tr>
				
			<%
			  
			apintI = apintI + 1
		Loop
		%>
	</table>
	
	<input type="hidden" name="hidGyoshaCd" value="<%=aglngGyoshaCd%>">				<!--業者CD-->
	<input type="hidden" name="hidSessionId" value="<%=Request("hidSessionId")%>">	<!--ｾｯｼｮﾝID-->
	<input type="hidden" name="hidUserId" value="<%=Request("hidUserId")%>">		<!--ﾕｰｻﾞｰID-->
	<input type="hidden" name="hidHakkoKbn" value="1">								<!--発行区分-->		
	<input type="hidden" name="hidShukkabiF" value="<%=agstrShukkabiF%>">			<!--出荷日FROM-->
	<input type="hidden" name="hidMeisaiCnt">										<!--明細カウント-->
	<input type="hidden" name="hidGyoshaEigyoCd" value="<% = agintGyoshaEigyoCd %>">
	
	</form>
	</center>
	</body>
	</html>

<%
	call csChkChgVal("frmMeisai.chkSentaku")
end sub
%>

<%
Sub asMsgHTML(apstrMsg1,apstrMsg2)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  版数　　　: 001
'*  機能概要　: メッセージHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2006/01/26 Rev 6.1.28 新規作成 by Abe
'************************************************************************

	'HTML作成
	%>
	<body onload="ajButtonOn();">
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<center>
				<font color="red" size="4">
				<strong><%=apstrMsg1%><br><%=apstrMsg2%>
				</strong>
				</font>
			</center>
			</td>
		</tr>
	</table>
	</center>
	</body>
	</html>
	<%
end sub
%>
