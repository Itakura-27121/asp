<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名  : hinshitsukikaku.asp
'*  機能概要    : 品質規格ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳを表示
'*  備考        : 
'*  更新履歴    : 2010/07/23 Rev 10.6.29 新規作成  by M.Iiduka
'*              : Rev 16.12.20 品質規格行数($区切り数)が検査項目/管理基準/検査頻度いずれか一致しない場合エラーとなる不具合修正 by tamura
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim apKensaKoumoku
Dim apKanriKijun
Dim apKensaHindo
Dim apMsg
Dim apFlg		'表入力用引継ぎﾃﾞｰﾀ

	call asMain

sub asMain

	'セッションチェック
	if not cfSessionChk then exit sub
	
	apFlg = Request("hidFlg")

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if not cfConnectDatabase() then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(siyosizai.asp):" & err.Description, "Error","fmf020")
		Call asDispHtml(99)
		exit sub
	end If
	
	if apFlg = "1" then	'表入力ﾎﾞﾀﾝからの遷移
		call asInputHTML()
	else
		'項目名表示
		call asEditHTML()
	end if
	
end sub

sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 画面表示
'*  引数　　　: なし
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/07/23 Rev 10.6.29 新規作成  by M.Iiduka
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xKomoku()
Dim xIdx

	xSql = "SELECT [品質規格（検査項目）],[品質規格（管理基準）],[品質規格（検査頻度）] "

	if Request("HyojiFlg") <> 2 then
		xSql = xSql & "FROM WM_FDB商品情報_品質詳細2 "
		xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' "
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or Request("kanrenUserID")<>"" then
			xSql = xSql & "AND 業者CD=0 "		
		else
			xSql = xSql & "AND 業者CD=" & SESSION("Wk_ComCd") & " "
		end if
		xSql = xSql & "AND メーカーコード='" & Request("wkMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
	else
		xSql = xSql & "FROM M_FDB商品情報_品質詳細2 "
		xSql = xSql & "WHERE 業者CD=" & Request("gyosyaCd") & " "
		xSql = xSql & "AND メーカーコード='" & Request("wkMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
	end if
	xResult = cfMkArraySearchData(xSql,xTemp,xKomoku,true)
	select case xResult
	case SQL_NG, SQL_DATA_NONE
		apMsg="表示する品質規格データは登録されていません。"
	case SQL_SUCCESS  '成功
		if IsNull(xKomoku(0,0)) or Trim(xKomoku(0,0))="" then
			apMsg="表示する品質規格データは登録されていません。"
		else
			'$で区切る
			apKensaKoumoku=Split(xKomoku(0,0),"$")
			apKanriKijun=Split(xKomoku(1,0),"$")
			apKensaHindo=Split(xKomoku(2,0),"$")
		end if		
	end select
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>品質規格</title>
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</HEAD>
<BODY>
<form name="frmGenzairyo" action=genzairyo.asp method="post" target="_self">
<h5>&nbsp;&nbsp;品質規格</h5>
<% if apMsg="" then %>
<table width="100%" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr height="20px">
		<td class="tdHead" align="center" width="33%"><font class="font01">品質規格(検査項目)</font></td>
		<td class="tdHead" align="center" width="33%"><font class="font01">品質規格(管理基準)</font></td>
		<td class="tdHead" align="center" width="33%"><font class="font01">品質規格(検査頻度)</font></td>
	</tr>
	<% for xIdx=0 to ubound(apKensaKoumoku) %>
	<% if apKensaKoumoku(xIdx)<>"" or apKanriKijun(xIdx) or apKensaHindo(xIdx) then %>
	<tr height="20px">
		<td class="tdData" width="33%">&nbsp;&nbsp;<%=apKensaKoumoku(xIdx)%></td>
		<td class="tdData" width="33%">&nbsp;&nbsp;<%=apKanriKijun(xIdx)%></td>
		<td class="tdData" width="33%">&nbsp;&nbsp;<%=apKensaHindo(xIdx)%></td>
	</tr>
	<% end if %>
	<% next %>
</table>
<% else %>
	<br><br>
	<p align="center"><font class="font02"><%=apMsg%></font></p>
<% end if %>
<table  width="90%"  ALIGN="center" height="50">
	<tr align="center"><td width="50%">
		<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:110px;">	</td>
	</tr>
</table>
	<input type="hidden" name="hidPhase">
</form>
</BODY>
</HTML>
<%end sub%>

<%
sub asInputHTML()
'************************************************************************
'*  関数名      : asInputHTML() 
'*  機能概要    : 入力画面表示
'*  引数        : なし
'*  備考        :
'*  更新履歴    : 2010/07/23 Rev 10.6.29 新規作成  by M.Iiduka
'*              : Rev16.12.20    品質規格行数($区切り数)が検査項目/管理基準/検査頻度いずれか一致しない場合エラーとなる不具合修正 by tamura
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx
Dim xCnt
Dim xlngMaxIdx        '最大index（ループ回数）
Dim xblnExistsData    '品質規格（検査項目・管理基準・検査頻度）いずれかのデータ有無

	apKensaKoumoku = ""
	apKanriKijun = ""
	apKensaHindo = ""
	xCnt = 0
    xlngMaxIdx = 0
    xblnExistsData = False
    	
	'$で区切る
	if Request("hidData1") <> "" then
		apKensaKoumoku=Split(Request("hidData1"),"$")
		'$除きデータ
		xblnExistsData = (Replace(Request("hidData1"), "$", "") > "")
		'行数を求める
		xlngMaxIdx = ubound(apKensaKoumoku)
	end if
	if Request("hidData2") <> "" then
		apKanriKijun=Split(Request("hidData2"),"$")	
		'$除きデータ
        if not xblnExistsData then
		    xblnExistsData = (Replace(Request("hidData2"), "$", "") > "")
        end if
		'行数を求める
		if xlngMaxIdx < ubound(apKanriKijun) then
			xlngMaxIdx = ubound(apKanriKijun)
		end if
	end if
	if Request("hidData3") <> "" then
		apKensaHindo=Split(Request("hidData3"),"$")	
		'$除きデータ
        if not xblnExistsData then
		    xblnExistsData = (Replace(Request("hidData3"), "$", "") > "")
        end if
		'行数を求める
		if xlngMaxIdx < ubound(apKensaHindo) then
			xlngMaxIdx = ubound(apKensaHindo)
		end if
	end if
	
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>品質規格　表入力</title>
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</HEAD>
<script language="JavaScript">
<!--

//入力値を元テキストに反映
function afSetData(intNum, Idx)
{
	var apIndex
	var apData1
	var apData2
	var apData3
	var xIdx
	
	apIndex = 0
	apData1 = ''
	apData2 = ''
	apData3 = ''
	while (apIndex <= document.frmHinshitsu.hidRecCnt.value-1) {
		if ((document.frmHinshitsu.elements["kensaKoumoku" + apIndex].value != '') || 
			(document.frmHinshitsu.elements["kanriKijun" + apIndex].value != '') || 
			(document.frmHinshitsu.elements["kensaHindo" + apIndex].value != '')){
			apData1 = apData1 + document.frmHinshitsu.elements["kensaKoumoku" + apIndex].value + '$'
			apData2 = apData2 + document.frmHinshitsu.elements["kanriKijun" + apIndex].value + '$'
			apData3 = apData3 + document.frmHinshitsu.elements["kensaHindo" + apIndex].value + '$'
		}
		apIndex++;
	}
	apData1=apData1.substr(0,apData1.length-1);
	apData2=apData2.substr(0,apData2.length-1);
	apData3=apData3.substr(0,apData3.length-1);
	opener.document.frmMeisai.input366.value = apData1;
	opener.document.frmMeisai.input367.value = apData2;	
	opener.document.frmMeisai.input368.value = apData3;	
	if (intNum=='366') {
		xIdx = Idx
	} else {
		xIdx = Idx - 1
	}
	opener.document.frmMeisai.hidCtgryData[xIdx].value = apData1;
	opener.document.frmMeisai.hidCtgryData[xIdx+1].value = apData2;
	opener.document.frmMeisai.hidCtgryData[xIdx+2].value = apData3;
}

//一番下に行追加
function addTableLast()
{
	var xtable = document.getElementById("hinshitsuTbl");
	var xRow_count = xtable.rows.length;
	var xTr = xtable.insertRow(xRow_count);
	var xCnt = xRow_count + 1
	
	var xTd0 = xTr.insertCell(0);	//行番号
	xTd0.setAttribute("align", "center");
	xTd0.className = "tdData";
	xTd0.innerHTML = "<font style='width:100%;text-align:center;'>" + xCnt + "</font>";

	var xTd1 = xTr.insertCell(1);	//検査項目
	xTd1.className = "tdData";
	xTd1.innerHTML = "<input type='text' name='kensaKoumoku" + xRow_count + "' style='width:160px'>";
	
	var xTd2 = xTr.insertCell(2);	//管理基準
	xTd2.className = "tdData";
	xTd2.innerHTML = "<input type='text' name='kanriKijun" + xRow_count + "' style='width:160px'>";
	
	var xTd3 = xTr.insertCell(3);	//検査頻度
	xTd3.className = "tdData";
	xTd3.innerHTML = "<input type='text' name='kensaHindo" + xRow_count + "' style='width:160px'>";
	
	document.frmHinshitsu.hidRecCnt.value = xCnt
}

//-->
</script>

<BODY>
<form name="frmHinshitsu" action=hinshitsukikaku.asp method="post" target="_self">
<h5>&nbsp;&nbsp;品質規格　表入力</h5>
<br>
｢品質規格(検査項目)｣｢品質規格(管理基準)｣「品質規格(検査頻度)｣の入力を行います。<br>
入力後のデータは区切り文字として$を使用します。<br>
｢品質規格(管理基準)｣や「品質規格(検査頻度)｣に$を使用しないでください。
<br>
<!-- 入力値反映 -->
<table width="100%" border="0" cellspacing="0" cellpadding="0">
	<tr height="30px"><td align="right">
	<input type="button" value="入力値反映" name="btnHanei" style="width:100px;height:20px;background-color:tomato;color:white;" 
		onclick="afSetData(<%=Request("hidNum")%>,<%=Request("hidIdx")%>);top.window.close();">
	</td></tr>
</table>
<!-- ﾍｯﾀﾞ -->
<table width="100%" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr height="20px">
		<td class="tdHead" align="center" width="10%"><font class="font01">番号</font></td>
		<td class="tdHead" align="center" width="30%"><font class="font01">品質規格(検査項目)</font></td>
		<td class="tdHead" align="center" width="30%"><font class="font01">品質規格(管理基準)</font></td>
		<td class="tdHead" align="center" width="30%"><font class="font01">品質規格(検査頻度)</font></td>
	</tr>
</table>
<!-- ﾃﾞｰﾀ -->
<table id="hinshitsuTbl" width="100%" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
  <% if not xblnExistsData then %>
    <%'入力値がないので、空行作成 %>
		<% xCnt = xCnt + 1 %>
	<tr height="20px">
		<td class="tdData" align="center" width="10%"><%=xCnt%></td>
		<td class="tdData" width="30%">
			<input type="text" style="width:160px;" name="kensaKoumoku0" value="">
		</td>
		<td class="tdData" width="30%">
			<input type="text" style="width:160px" name="kanriKijun0" value="">
		</td>
		<td class="tdData" width="30%">
			<input type="text" style="width:160px" name="kensaHindo0" value="">
		</td>
	</tr>  
  <% else %>
    <% for xIdx=0 to xlngMaxIdx %>
		<% xCnt = xCnt + 1 %>
	<tr height="20px">
		<td class="tdData" align="center" width="10%"><%=xCnt%></td>
		<td class="tdData" width="30%">
			<% if Request("hidData1") <> "" then %>
				<% if ubound(apKensaKoumoku) < xIdx then %>
				<input type="text" style="width:160px" name="kensaKoumoku<%=xIdx%>" value="">
				<% else %>
				<input type="text" style="width:160px;" name="kensaKoumoku<%=xIdx%>" value="<%=apKensaKoumoku(xIdx)%>">
				<% end if %>
			<% else %>
				<input type="text" style="width:160px" name="kensaKoumoku<%=xIdx%>" value="">
			<% end if %>
		</td>
		<td class="tdData" width="30%">
		<% if Request("hidData2") <> "" then %>
			<% if ubound(apKanriKijun) < xIdx then %>
			<input type="text" style="width:160px" name="kanriKijun<%=xIdx%>" value="">
			<% else %>
			<input type="text" style="width:160px;" name="kanriKijun<%=xIdx%>" value="<%=apKanriKijun(xIdx)%>">
			<% end if %>
		<% else %>
			<input type="text" style="width:160px" name="kanriKijun<%=xIdx%>" value="">
		<% end if %>
		</td>
		<td class="tdData" width="30%">
		<% if Request("hidData3") <> "" then %>
			<% if ubound(apKensaHindo) < xIdx then %>
			<input type="text" style="width:160px" name="kensaHindo<%=xIdx%>" value="">
			<% else %>
			<input type="text" style="width:160px;" name="kensaHindo<%=xIdx%>" value="<%=apKensaHindo(xIdx)%>">
			<% end if %>
		<% else %>
			<input type="text" style="width:160px" name="kensaHindo<%=xIdx%>" value="">
		<% end if %>
		</td>
	</tr>
	<% next %>
  <% end if %>
	<input type="hidden" name="hidRecCnt" value="<%=xCnt%>">
</table>
<!-- ﾎﾞﾀﾝ -->
<table  width="90%"  ALIGN="center" height="50">
	<tr align="center">
		<td width="50%">
		<input type="button" name="btnAdd" value="行追加" onclick="addTableLast();" style="width:80px;">
		</td>		
		<td width="50%">
		<input type="button" name="btnClose" value="閉じる" onclick="top.window.close();" style="width:80px;">
		</td>
	</tr>
</table>
</form>
</BODY>
</HTML>
<%
end sub
%>