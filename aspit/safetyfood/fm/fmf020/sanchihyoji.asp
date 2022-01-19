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
'*  ファイル名  : sanchuhyoji.asp
'*  機能概要    : 産地表示ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳを表示
'*  備考        : 
'*  更新履歴    : 2009/04/09  新規作成  by 土井
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim apMeisyo
Dim apSanchi
Dim apWariai
Dim apMsg
Dim apFlg		'表入力用引継ぎﾃﾞｰﾀ

	call asMain

sub asMain

	'セッションチェック
	if not cfSessionChk then exit sub
	
	apFlg = Request("hidFlg")
	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if not cfConnectDatabase() then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(sanchuhyoji.asp):" & err.Description, "Error","fmf020")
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
'*  更新履歴　: 2009/04/09 Rev 9.4.9 メーカー対応  by 土井 
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xKomoku()
Dim xIdx

	xSql = "SELECT 産地表示対象原材料の名称,産地表示対象原材料の産地,対象原材料に占める表示産地原材料の割合 "
'---- upd-sta (Rev 10.1.4) by y.ikematsu ----
	'if SESSION("HyojiFlg")<>2 then
	if Request("HyojiFlg") <> 2 then
'---- upd-end (Rev 10.1.4) by y.ikematsu ----
		xSql = xSql & "FROM WM_FDB商品情報_表示2 "
		xSql = xSql & "WHERE SESSIONID='" & Session.SessionID & "' "
		'Rev 9.11.4 hashimoto---s
		'if cstr(SESSION("wk_ComType")) = CON_MAKERKBN then		'Rev 9.4.9
		if cstr(SESSION("wk_ComType")) = CON_MAKERKBN or Request("kanrenUserID")<>"" then		'Rev 9.4.9
		'Rev 9.11.4 hashimoto---e
			xSql = xSql & "AND 業者CD=0 "		
		else
			xSql = xSql & "AND 業者CD=" & SESSION("Wk_ComCd") & " "
		end if
		'Rev 9.11.4 hashimoto---s
		'xSql = xSql & "AND メーカーコード='" & SESSION("Wk_MakerCd") & "' "
		'xSql = xSql & "AND メーカープライベートコード='" & SESSION("Wk_MakerPrvCd") & "' "
		'xSql = xSql & "AND 共通商品コード='" & SESSION("Wk_CmGoodsCd") & "'"
		xSql = xSql & "AND メーカーコード='" & Request("wkMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		'Rev 9.11.4 hashimoto---e
	else
		xSql = xSql & "FROM M_FDB商品情報_表示2 "
		'Rev 9.11.4 hashimoto---s
		'xSql = xSql & "WHERE 業者CD=" & SESSION("GyosyaCd") & " "
		'xSql = xSql & "AND メーカーコード='" & SESSION("Wk_MakerCd") & "' "
		'xSql = xSql & "AND メーカープライベートコード='" & SESSION("Wk_MakerPrvCd") & "' "
		'xSql = xSql & "AND 共通商品コード='" & SESSION("Wk_CmGoodsCd") & "'"
		xSql = xSql & "WHERE 業者CD=" & Request("gyosyaCd") & " "
		xSql = xSql & "AND メーカーコード='" & Request("wkMakerCd") & "' "
		xSql = xSql & "AND メーカープライベートコード='" & Request("wkMakerPrvCd") & "' "
		xSql = xSql & "AND 共通商品コード='" & Request("wkCmGoodsCd") & "'"
		'Rev 9.11.4 hashimoto---e	
	end if
	xResult = cfMkArraySearchData(xSql,xTemp,xKomoku,true)
	select case xResult
	case SQL_NG, SQL_DATA_NONE
		apMsg="表示する産地表示対象原材料データは登録されていません。"
	case SQL_SUCCESS  '成功
		if IsNull(xKomoku(0,0)) or Trim(xKomoku(0,0))="" then
			apMsg="表示する産地表示対象原材料データは登録されていません。"
		else
			'$で区切る
			apMeisyo=Split(xKomoku(0,0),"$")
			apSanchi=Split(xKomoku(1,0),"$")
			apWariai=Split(xKomoku(2,0),"$")
		end if		
	end select
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>産地表示対象原材料</title>
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</HEAD>
<BODY>
<form name="frmGenzairyo" action=genzairyo.asp method="post" target="_self">
<h5>&nbsp;&nbsp;産地表示対象原材料</h5>
<% if apMsg="" then %>
<table width="100%" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr height="20px">
		<td class="tdHead" align="center" width="35%"><font class="font01">産地表示対象原材料の名称</font></td>
		<td class="tdHead" align="center" width="35%"><font class="font01">産地表示対象原材料の産地</font></td>
		<td class="tdHead" align="center" width="30%"><font class="font01">産地表示対象原材料の割合</font></td>
	</tr>
	<% for xIdx=0 to ubound(apMeisyo) %>
	<% if apMeisyo(xIdx)<>"" or apSanchi(xIdx)<>"" or apWariai(xIdx)<>"" then %>
	<tr height="20px">
		<td class="tdData" width="35%">&nbsp;&nbsp;<%=apMeisyo(xIdx)%></td>
		<td class="tdData" width="35%">&nbsp;&nbsp;<%=apSanchi(xIdx)%></td>
		<td class="tdData" width="30%"align="right"><%=apWariai(xIdx)%>&nbsp;&nbsp;</td>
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
'*  更新履歴    : 2009/04/09 Rev 9.4.9 新規作成  by 土井 
'*              : Rev 12.3.30  1つでも入力がない場合エラーとなるバグ対応  by 土井
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xCnt
Dim xMax
Dim xDummy
Dim xCntMeisyo
Dim xCntSanchi
Dim xCntWariai

	apMeisyo = ""
	apSanchi = ""
	apWariai = ""
	xCnt = 0
	'$で区切る
	if Request("hidData1") <> "" then
		apMeisyo=Split(Request("hidData1"),"$")
		xDummy = Replace(Request("hidData1"), "$", "")
	end if
	if Request("hidData2") <> "" then
		apSanchi=Split(Request("hidData2"),"$")	
	end if
	if Request("hidData3") <> "" then
		apWariai=Split(Request("hidData3"),"$")	
	end if
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>産地表示対象原材料　表入力</title>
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
	while (apIndex <= document.frmSanchi.hidRecCnt.value-1) {
		if ((document.frmSanchi.elements["meisyo" + apIndex].value != '')||
			(document.frmSanchi.elements["sanchi" + apIndex].value != '')||
			(document.frmSanchi.elements["wariai" + apIndex].value != '')) {
			apData1 = apData1 + document.frmSanchi.elements["meisyo" + apIndex].value + '$'
			apData2 = apData2 + document.frmSanchi.elements["sanchi" + apIndex].value + '$'
			apData3 = apData3 + document.frmSanchi.elements["wariai" + apIndex].value + '$'
		}
		apIndex++;
	}
	apData1=apData1.substr(0,apData1.length-1);
	apData2=apData2.substr(0,apData2.length-1);
	apData3=apData3.substr(0,apData3.length-1);
	opener.document.frmMeisai.input336.value = apData1;
	opener.document.frmMeisai.input337.value = apData2;	
	opener.document.frmMeisai.input338.value = apData3;
	if (intNum=='336') {
		xIdx = Idx
	} else if (intNum=='337') {
		xIdx = Idx - 1
	} else {
		xIdx = Idx - 2
	}
	opener.document.frmMeisai.hidCtgryData[xIdx].value = apData1;
	opener.document.frmMeisai.hidCtgryData[xIdx+1].value = apData2;
	opener.document.frmMeisai.hidCtgryData[xIdx+2].value = apData3;
}

//一番下に行追加
function addTableLast()
{
	var xtable = document.getElementById("sanchiTbl");
	var xRow_count = xtable.rows.length;
	var xTr = xtable.insertRow(xRow_count);
	var xCnt = xRow_count + 1
	
	var xTd0 = xTr.insertCell(0);	//行番号
	xTd0.setAttribute("align", "center");
	xTd0.className = "tdData";
	xTd0.innerHTML = "<font style='width:100%;text-align:center;'>" + xCnt + "</font>";

	var xTd1 = xTr.insertCell(1);	//名称
	xTd1.className = "tdData";
	xTd1.innerHTML = "<input type='text' name='meisyo" + xRow_count + "' style='width:185px'>";	

	var xTd2 = xTr.insertCell(2);	//産地
	xTd2.className = "tdData";
	xTd2.innerHTML = "<input type='text' name='sanchi" + xRow_count + "' style='width:185px'>";	
	
	var xTd3 = xTr.insertCell(3);	//割合
	xTd3.className = "tdData";
	xTd3.innerHTML = "<input type='text' name='wariai" + xRow_count + "' style='width:120px' onblur='asCalcTotal()'>";
	
	document.frmSanchi.hidRecCnt.value = xCnt
}
//Rev 9.11.4 hashimoto---s
//合計値を計算
function asCalcTotal()
{
	var xTotal
	var apIndex
	
	var apIndex=0;
	var xTotal=0;
	
	while (apIndex <= document.frmSanchi.hidRecCnt.value-1) {
		if (document.frmSanchi.elements["wariai" + apIndex].value != '') {
			xTotal = xTotal + parseInt(toHankaku(document.frmSanchi.elements["wariai" + apIndex].value))
		}
		apIndex++;
	}
	document.frmSanchi.elements["total"].value=xTotal + "％";
}
function toHankaku(str)
{
	return str.replace(/[０-９]/g,function(str){return String.fromCharCode(str.charCodeAt(0)-65248);});
}
//Rev 9.11.4 hashimoto---e	
//-->
</script>

<BODY>
<form name="frmSanchi" action=sanchihyoji.asp method="post" target="_self">
<h5>&nbsp;&nbsp;産地表示対象原材料　表入力</h5>
<br>
[産地表示対象原材料の名称｣｢産地表示対象原材料の産地｣｢産地表示対象原材料の割合｣の入力を行います。<br>
入力後のデータは区切り文字として$を使用します。<br>
各項目に$を使用しないでください。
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
		<td class="tdHead" align="center" width="7%"><font class="font01">番号</font></td>
		<td class="tdHead" align="center" width="35%"><font class="font01">産地表示対象原材料の名称</font></td>
		<td class="tdHead" align="center" width="35%"><font class="font01">産地表示対象原材料の産地</font></td>
		<td class="tdHead" align="center" width="23%"><font class="font01">産地表示対象原材料の割合</font></td>
	</tr>
</table>
<!-- ﾃﾞｰﾀ -->
<table id="sanchiTbl" width="100%" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
  <% if (Request("hidData1")="" or xDummy="") and Request("hidData2")="" and Request("hidData3")="" then %>
		<% xCnt = xCnt + 1 %>
	<tr height="20px">
		<td class="tdData" align="center" width="7%"><%=xCnt%></td>
		<td class="tdData" width="35%">
			<input type="text" style="width:185px" name="meisyo0" value="">
		</td>
		<td class="tdData" width="35%">
			<input type="text" style="width:185px" name="sanchi0" value="">
		</td>
		<td class="tdData" width="23%">
			<% 'Rev 9.11.4 hashimoto---s %>
			<!--<input type="text" style="width:120px" name="wariai0" value="">-->
			<input type="text" style="width:120px" name="wariai0" value="" onblur="asCalcTotal()">
			<% 'Rev 9.11.4 hashimoto---e %>
		</td>
	</tr>  
  <% else %>
    <%	if Request("hidData1")="" then
			xCntMeisyo = -1 
		else
			xCntMeisyo = ubound(apMeisyo)
		end if
		if Request("hidData2")="" then
			xCntSanchi = -1
		else
			xCntSanchi = ubound(apSanchi)
		end if
	    if Request("hidData3")="" then
			xCntWariai = -1 
	    else
			xCntWariai = ubound(apWariai)
	    end if	   
		if xCntMeisyo >= xCntSanchi then
			xIdx2 = xCntMeisyo
			if xCntMeisyo < xCntWariai then
				xIdx2 = xCntWariai
			end if
		else
			xIdx2 = xCntSanchi
			if xCntSanchi < xCntWariai then
				xIdx2 = xCntWariai
			end if
		end if
	%>
    <% for xIdx=0 to xIdx2 %>
		<% xCnt = xCnt + 1 %>
	<tr height="20px">
		<td class="tdData" align="center" width="7%"><%=xCnt%></td>
		<td class="tdData" width="35%">
			<% if xCntMeisyo < xIdx then %>
			<input type="text" style="width:185px" name="meisyo<%=xIdx%>" value="">
			<% else %>
			<input type="text" style="width:185px" name="meisyo<%=xIdx%>" value="<%=apMeisyo(xIdx)%>">
			<% end if %>
		</td>
		<td class="tdData" width="35%">
			<% if xCntSanchi < xIdx then %>
			<input type="text" style="width:185px" name="sanchi<%=xIdx%>" value="">
			<% else %>
			<input type="text" style="width:185px" name="sanchi<%=xIdx%>" value="<%=apSanchi(xIdx)%>">
			<% end if %>
		</td>
		<td class="tdData" width="23%">
			<% if xCntWariai < xIdx then %>
			<% 'Rev 9.11.4 hashimoto---s %>
			<input type="text" style="width:120px" name="wariai<%=xIdx%>" value="" onblur="asCalcTotal()">
			<% 'Rev 9.11.4 hashimoto---e %>
			<% else %>
			<% 'Rev 9.11.4 hashimoto---s %>
			<input type="text" style="width:120px" name="wariai<%=xIdx%>" value="<%=apWariai(xIdx)%>" onblur="asCalcTotal()">
			<% 'Rev 9.11.4 hashimoto---e %>
			<% end if %>
		</td>
	</tr>
	<% next %>
  <% end if %>
	<input type="hidden" name="hidRecCnt" value="<%=xCnt%>">
</table>
<% 'Rev 9.11.4 hashiomoto---s %>
<!-- ﾌｯﾀｰ -->
<br> 
<table width="20%" align="right" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr height="20px">
		<td class="tdHead" align="center" width="100%"><font class="font01">合計</font></td>
	</tr>
	<tr height="20px">
		<td class="tdData" align="center" width="100%">
			<font style='width:100%;text-align:left;'><input type="text" style="width:120px" name="total" value=""></font>
		</td>
	</tr>
</table>
<br>
<br>
<br>
<% 'Rev 9.11.4 hashiomoto---e %>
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
<%end sub%>