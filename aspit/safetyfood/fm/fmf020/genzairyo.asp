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
'*  ファイル名  : genzairyo.asp
'*  機能概要    : 原材料ﾎﾟｯﾌﾟｱｯﾌﾟｳｨﾝﾄﾞｳを表示
'*  備考        : 
'*  更新履歴    : 2009/1/19  新規作成  by 土井 
'*              : 2009/04/09 Rev 9.4.9 メーカー対応  by 土井
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim apZairyo
Dim apHaigo
Dim apMsg
Dim apFlg		'表入力用引継ぎﾃﾞｰﾀ

	call asMain

sub asMain

	'セッションチェック
	if not cfSessionChk then exit sub
	
	apFlg = Request("hidFlg")

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if not cfConnectDatabase() then 
		call csOutputLogTxt(err.number, "DB接続ｴﾗｰ(genzairyo.asp):" & err.Description, "Error","fmf020")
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
'*  更新履歴　: 2008/11/04 Rev 8.11.04 新規作成  by 土井 
'*            : 2009/04/09 Rev 9.4.9 メーカー対応  by 土井
'*            : 2009/09/08 Rev 9.9.8 原材料のみ入力があり、配合の入力がない場合のバグ修正  by 山村
'************************************************************************
Dim xSql		'SQL
Dim xResult		'検索結果
Dim xTemp		'Temp
Dim xKomoku()
Dim xIdx

	xSql = "SELECT [原材料（個別）],[原材料（個別）の配合比率] "
'---- upd-sta (Rev 10.1.4) by y.ikematsu ----
	'if SESSION("HyojiFlg")<>2 then
	if Request("HyojiFlg") <> 2 then
'---- upd-end (Rev 10.1.4) by y.ikematsu ----
		xSql = xSql & "FROM WM_FDB商品情報_品質詳細 "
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
		xSql = xSql & "FROM M_FDB商品情報_品質詳細 "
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
		apMsg="表示する原材料データは登録されていません。"
	case SQL_SUCCESS  '成功
		if IsNull(xKomoku(0,0)) or Trim(xKomoku(0,0))="" then
			apMsg="表示する原材料データは登録されていません。"
		else
			'$で区切る
			apZairyo=Split(xKomoku(0,0),"$")
			if IsNull(xKomoku(1,0)) or Trim(xKomoku(1,0))="" then
				redim apHaigo(ubound(apZairyo))
			else
				apHaigo=Split(xKomoku(1,0),"$")
			end if
		end if		
	end select
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>原材料配合比率</title>
<link rel="StyleSheet" type="text/css" href="../../common/ss_fm.css">
</HEAD>
<BODY>
<form name="frmGenzairyo" action=genzairyo.asp method="post" target="_self">
<h5>&nbsp;&nbsp;原材料配合比率</h5>
<% if apMsg="" then %>
<table width="100%" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr height="20px">
		<td class="tdHead" align="center" width="50%"><font class="font01">原材料</font></td>
		<td class="tdHead" align="center" width="50%"><font class="font01">配合比率</font></td>
	</tr>
	<% for xIdx=0 to ubound(apZairyo) %>
	<% if apZairyo(xIdx)<>"" or apHaigo(xIdx)<>"" then %>
	<tr height="20px">
		<td class="tdData" width="50%">&nbsp;&nbsp;<%=apZairyo(xIdx)%></td>
		<td class="tdData" width="50%" align="right"><%=apHaigo(xIdx)%>&nbsp;&nbsp;</td>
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
'*              : Rev 12.3.30 どちらか一方しか入力がない場合にエラーとなっていたバグ対応  by 土井
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim xIdx
Dim xIdx2
Dim xCnt
Dim xDummy

	apZairyo = ""
	apHaigo = ""
	xCnt = 0
	'$で区切る
	if Request("hidData1") <> "" then
		apZairyo=Split(Request("hidData1"),"$")
		xDummy = Replace(Request("hidData1"), "$", "")
	end if
	if Request("hidData2") <> "" then
		apHaigo=Split(Request("hidData2"),"$")	
	end if
%>
<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<title>原材料配合比率　表入力</title>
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
	var xIdx
		
	apIndex = 0
	apData1 = ''
	apData2 = ''
	while (apIndex <= document.frmGenzairyo.hidRecCnt.value-1) {
		if ((document.frmGenzairyo.elements["zairyo" + apIndex].value != '')||
			(document.frmGenzairyo.elements["haigo" + apIndex].value != '')) {
			apData1 = apData1 + document.frmGenzairyo.elements["zairyo" + apIndex].value + '$'
			apData2 = apData2 + document.frmGenzairyo.elements["haigo" + apIndex].value + '$'
		}
		apIndex++;
	}
	opener.document.frmMeisai.input351.value = apData1;
	opener.document.frmMeisai.input352.value = apData2;	
	if (intNum=='351') {
		xIdx = Idx
	} else {
		xIdx = Idx - 1
	}
	opener.document.frmMeisai.hidCtgryData[xIdx].value = apData1;
	opener.document.frmMeisai.hidCtgryData[xIdx+1].value = apData2;
}

//一番下に行追加
function addTableLast()
{
	var xtable = document.getElementById("genzairyoTbl");
	var xRow_count = xtable.rows.length;
	var xTr = xtable.insertRow(xRow_count);
	var xCnt = xRow_count + 1
	
	var xTd0 = xTr.insertCell(0);	//行番号
	xTd0.setAttribute("align", "center");
	xTd0.className = "tdData";
	xTd0.innerHTML = "<font style='width:100%;text-align:center;'>" + xCnt + "</font>";

	var xTd1 = xTr.insertCell(1);	//原材料
	xTd1.className = "tdData";
	xTd1.innerHTML = "<input type='text' name='zairyo" + xRow_count + "' style='width:240px'>";	

	var xTd2 = xTr.insertCell(2);	//配合比率
	xTd2.className = "tdData";
	xTd2.innerHTML = "<input type='text' name='haigo" + xRow_count + "' style='width:240px' onblur='asCalcTotal()'>";

	document.frmGenzairyo.hidRecCnt.value = xCnt
}

//Rev 9.11.4 hashimoto---s
//合計値を計算
function asCalcTotal()
{
	var xTotal
	var apIndex
	
	var apIndex=0;
	var xTotal=0;
	
	while (apIndex <= document.frmGenzairyo.hidRecCnt.value-1) {
		if (document.frmGenzairyo.elements["haigo" + apIndex].value != '') {
			xTotal = xTotal + parseFloat(toHankaku(document.frmGenzairyo.elements["haigo" + apIndex].value))
		}
		apIndex++;
	}
	document.frmGenzairyo.elements["total"].value=xTotal + "％";
}

function toHankaku(str)
{
	var str2=str.replace("．",".")
	return str2.replace(/[０-９]/g,function(str2){return String.fromCharCode(str2.charCodeAt(0)-65248);});
}
//Rev 9.11.4 hashimoto---e	
//-->
</script>

<BODY>
<form name="frmGenzairyo" action=genzairyo.asp method="post" target="_self">
<h5>&nbsp;&nbsp;原材料配合比率　表入力</h5>
<br>
｢原材料(個別)｣｢原材料(個別)の配合比率｣の入力を行います。<br>
入力後のデータは区切り文字として$を使用します。<br>
原材料名称や配合率に$を使用しないでください。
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
		<td class="tdHead" align="center" width="45%"><font class="font01">原材料(個別)</font></td>
		<td class="tdHead" align="center" width="45%"><font class="font01">原材料(個別)の配合比率</font></td>
	</tr>
</table>
<!-- ﾃﾞｰﾀ -->
<table id="genzairyoTbl" width="100%" align="center" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
  <!-- 原材料も配合比率も両方入っていない場合 -->
  <% if (Request("hidData1")="" or xDummy="") and Request("hidData2")="" then %>
		<% xCnt = xCnt + 1 %>
	<tr height="20px">
		<td class="tdData" align="center" width="10%"><%=xCnt%></td>
		<td class="tdData" width="45%">
			<% 'Rev 9.11.4 hashimoto---s %>
			<!--<input type="text" style="width:240px" name="zairyo0" value="">-->
			<input type="text" style="width:240px" name="zairyo0" value="" onblur="asCalcTotal()">
			<% 'Rev 9.11.4 hashimoto---e %>
		</td>
		<td class="tdData" width="45%">
			<% 'Rev 9.11.4 hashimoto---s %>
			<!--<input type="text" style="width:240px" name="haigo0" value="">-->
			<input type="text" style="width:240px" name="haigo0" value="" onblur="asCalcTotal()">
			<% 'Rev 9.11.4 hashimoto---e %>
		</td>
	</tr>  

  <!-- 原材料のみ入っている場合 -->
  <% elseif (Request("hidData1")<>"" or xDummy <> "") and Request("hidData2")="" then %>
    <% for xIdx=0 to ubound(apZairyo) %>
	<% xCnt = xCnt + 1 %>
	<tr height="20px">
		<td class="tdData" align="center" width="10%"><%=xCnt%></td>
		<td class="tdData" width="45%">
			<input type="text" style="width:240px" name="zairyo<%=xIdx%>" value="<%=apZairyo(xIdx)%>">
		</td>
		<td class="tdData" width="45%">
			<input type="text" style="width:240px" name="haigo<%=xIdx%>" value="">
		</td>
	</tr>
	<% next %>

  <!-- 配合のみ入っている場合 -->
  <% elseif (Request("hidData1")="" or xDummy = "") and Request("hidData2")<>"" then %>
    <% for xIdx=0 to ubound(apHaigo) %>
	<% xCnt = xCnt + 1 %>
	<tr height="20px">
		<td class="tdData" align="center" width="10%"><%=xCnt%></td>
		<td class="tdData" width="45%">
			<input type="text" style="width:240px" name="zairyo<%=xIdx%>" value="" onblur="asCalcTotal()">
		</td>
		<td class="tdData" width="45%">
		<input type="text" style="width:240px;" name="haigo<%=xIdx%>" value="<%=apHaigo(xIdx)%>">
		</td>
	</tr>
	<% next %>

  <% else %>
	<%	if ubound(apZairyo) >= ubound(apHaigo) then
			xIdx2 = ubound(apZairyo)
		else
			xIdx2 = ubound(apHaigo)
		end if
	%>
    <% for xIdx=0 to xIdx2 %>
		<% xCnt = xCnt + 1 %>
	<tr height="20px">
		<td class="tdData" align="center" width="10%"><%=xCnt%></td>
		<td class="tdData" width="45%">
		<% if ubound(apZairyo) < xIdx then %>
			<input type="text" style="width:240px" name="zairyo<%=xIdx%>" value="">
		<% else %>
			<input type="text" style="width:240px" name="zairyo<%=xIdx%>" value="<%=apZairyo(xIdx)%>">
		<% end if %>
		</td>
		<td class="tdData" width="45%">
		<% if Request("hidData2") <> "" then %>
			<% if ubound(apHaigo) < xIdx then %>
			<% 'Rev 9.11.4 hashimoto---s %>
			<input type="text" style="width:240px" name="haigo<%=xIdx%>" value="" onblur="asCalcTotal()">
			<% 'Rev 9.11.4 hashimoto---e %>
			<% else %>
			<% 'Rev 9.11.4 hashimoto---s %>
			<input type="text" style="width:240px" name="haigo<%=xIdx%>" value="<%=apHaigo(xIdx)%>" onblur="asCalcTotal()">
			<% 'Rev 9.11.4 hashimoto---e %>
			<% end if %>
		<% else %>
			<!-- Rev 9.11.4 hashimoto---s -->
			<input type="text" style="width:240px" name="haigo<%=xIdx%>" value="" onblur="asCalcTotal()">
			<!-- Rev 9.11.4 hashimoto---e -->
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
<table width="45%" align="right" border="1" cellspacing="1" cellpadding="1" bordercolor="black">
	<tr height="20px">
		<td class="tdHead" align="center" width="100%"><font class="font01">合計</font></td>
	</tr>
	<tr height="20px">
		<td class="tdData" align="center" width="100%">
			<font style="width:100%;text-align:left;"><input type="text" style="width:240px" name="total" value=""></font>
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