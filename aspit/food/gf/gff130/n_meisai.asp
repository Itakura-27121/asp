<%@ Language=VBScript %>
<% Option Explicit %>
<% 
'************************************************************************
'*  ファイル名　  : n_meisai.asp
'*  機能概要　　　: 小口現金伝票の明細を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  　　　　　　　: 2008/12/02 Ver 8.11.13 確定フラグの追加/桁数修正/店舗毎の締による修正 by 北原
'*  　　　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
<link rel="StyleSheet" type="text/css" href="<%= GF_StyleSheet %>">

<script Language="JavaScript">
<!--
    history.forward(); 
    function CommandKakuteiOK()
    {
        parent.fraCommand.kakuteiimg.removeAttribute("disabled");
        parent.fraCommand.kakuteiimg.src="../images/kakutei.gif";
    }
-->
</script>
</head>

<%
	
	Dim apintKigyoCd		'企業CD
	Dim apintShinkiFlg      '新規=0;既存=1 
	
	Dim apstrKamokuTbl()	'科目格納ﾃｰﾌﾞﾙ
	Dim apintKamokuCnt		'科目件数
	
	Dim apstrMeisaiTbl()	'伝票明細格納ﾃｰﾌﾞﾙ
	Dim apintMeisaiCnt		'伝票明細件数


	'メイン
	call Main
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'企業コードセット　
    apintKigyoCd=Session("wk_ComCD")

	'新規=0;既存=1
	apintShinkiFlg = cint(request("hidShinki"))

	select case request("hidPhase") 
	
	'★表示
	case "0" 
	
		'既存伝票表示時		
		if apintShinkiFlg = 1 then
		
			'伝票の明細情報取得
			if not afGetDenpyo then exit sub			

		end if
		
		'小口現金科目を取得
		if not afGetKamoku then exit sub
	
		'HTML文作成
		call asEditHTML
		
	
	'★確定ボタン押下
	case "1" 
	
		'DB接続
		if cfConnectDatabase = false then exit sub
	
		'購入日が締済でないかチェック
		if not afChkShime then exit sub	

		'トランザクション開始
		objConn.BeginTrans	
	
		'既存伝票更新時
		if apintShinkiFlg = 1 then
			
			'一旦現データを削除
			if not afDelDenpyo then exit sub	
		
		end if
		
		'伝票登録
		if not afInsDenpyo() then exit sub
		
		'コミット
		objConn.CommitTrans
	
		'DBクローズ
		call cfCloseDatabase 
	
	
	end select
	

End sub
%>

<%
function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 対象の小口現金伝票を取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'************************************************************************
Dim xSql

afGetKamoku = false

	xSql = "select 科目CD, 科目名称 from M_小口現金科目 "
	xSql = xSql & "where 企業CD=" & apintKigyoCd
	xSql = xSql & "  and 小口区分=1 " 
	
	'検索データの取得
	select case cfMkArraySearchData(xSql,apintKamokuCnt,apstrKamokuTbl,true)
    
	case SQL_DATA_NONE
	'データ無し処理
		call asMsgHTML("小口現金科目マスタの登録がありません")
		exit function
	case SQL_NG
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afGetKamoku(n_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
		exit function
	case else

	end select	

afGetKamoku = true

end function
%>

<%
function afGetDenpyo()
'************************************************************************
'*  関数名　　: function afGetDenpyo() 
'*  版数　　　: 001
'*  機能概要　: 対象の伝票明細を取得（既存伝票表示時）
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'************************************************************************
Dim xSql

afGetDenpyo = false

	xSql = "select 科目CD,品目,数量,金額 from F_小口現金出金F "
	xSql = xSql & "where 企業CD=" & apintKigyoCd
	xSql = xSql & "  and 店舗CD=" & request("hidTenpoCd")
	xSql = xSql & "  and 伝票番号=" & request("hidDenpyoNo")
	xSql = xSql & "  and 年月日='" & request("hidDate") & "' "
	xSql = xSql & "  and 科目CD<>0"
	xSql = xSql & "order by 行番号 "
	
	'検索データの取得
	select case cfMkArraySearchData(xSql,apintMeisaiCnt,apstrMeisaiTbl,true)
    
	case SQL_DATA_NONE
	'データ無し処理
		'call asMsgHTML("検索対象データがありませんでした")
		'exit function
	case SQL_NG
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afGetDenpyo(n_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
		exit function
	case else

	end select	

afGetDenpyo = true

end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  　　　　　: 2008/11/28 Ver 8.11.13 品目桁数変更による修正 by 北原
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************
	Dim xIdx
	Dim xRowIdx	
	Dim xDisable
	
	'締済もしくは確定済の場合、操作不可に
	if cstr(request("hidShimeFlg")) = "1" or cstr(request("hidKakuteiFlg")) = "1" then
	    xDisable = "Disabled"
	else
	    xDisable = ""
	end if		

	%>
	<body >

	<form action="n_meisai.asp" method="post" name="frmMeisai" target="fraMeisai_n">
	
	<table id="Meisaitbl" WIDTH="900px" bgcolor="<%= GF_TABLE_FIELD %>"  ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<%= GF_TABLE_BORDERCOLOR %>" bordercolordark="<%= GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<%=GF_TABLE_BORDERCOLORLIGHT %>">
<!--ﾍｯﾀﾞｰ-->
		<tr bgcolor="<%= GF_TABLE_TITLE %>" HEIGHT="23px" align="center">
			<td WIDTH="230px"><font color="white">科目名</font></td>
			<td WIDTH="430px"><font color="white">品目</font></td>
			<td WIDTH="100px"><font color="white">数量</font></td>
			<td WIDTH="100px"><font color="white">購入金額</font></td>
			<td width="40px" ><font color="white">削除</font></td>
		</tr>
		
<!--明細行-->
	
	<% 	'★新規伝票表示時--1行目のみ空表示 %>
	
	<%if apintShinkiFlg = 0 then%>
		<tr bgcolor="<%= GF_TABLE_FIELD %>" height"25px" align="center">
			<td>
				<select size='1' name='selKamoku' style='WIDTH:100%;' onchange="asjReCompute();">
				  <%for xIdx = 0 to ubound(apstrKamokuTbl,2)%>
					<option value='<%=apstrKamokuTbl(0,xIdx)%>'><%=apstrKamokuTbl(1,xIdx)%></option>
				  <%next%>
				</select>
			</td>
			<td ALIGN="right">
				<input type='text' name='txtHinmoku' style='WIDTH:100%;' maxlength="100">
			</td>		
			<td ALIGN="right">
				<input type='text' name='txtSuryo' style='WIDTH:100%;text-align:right;' onblur="afChkSuryo(this)" maxlength="6">
			</td>
			<td ALIGN="right">
				<input type='text' name='txtKingaku' style='WIDTH:100%;text-align:right;' onblur="afChkKingaku(this)" maxlength="8">
			</td>
			<td align="center">
				<input type="checkbox" name="chkDel0" value="1" onclick='asjRowDisable(0,this.checked);asjReCompute();'>
			</td>
		</tr>

		<input type="hidden" name="hidRowCount" value=1>
		
	<%else%>
	
	<% 	'★既存伝票表示時--明細行数分表示 %>
		
		<% for xRowIdx = 0 to apintMeisaiCnt -1 %>

			<tr bgcolor="<%= GF_TABLE_FIELD %>" height"25px" align="center">
				<td>
					<select size='1' name='selKamoku' style='WIDTH:100%;' <%=xDisable%> onchange="asjReCompute();">
					  <%for xIdx = 0 to ubound(apstrKamokuTbl,2)%>
					     <%if ccur(apstrKamokuTbl(0,xIdx)) = ccur(apstrMeisaiTbl(0,xRowIdx)) then %>
						    <option value='<%=apstrKamokuTbl(0,xIdx)%>' selected ><%=apstrKamokuTbl(1,xIdx)%></option>
						 <%else%>
						    <option value='<%=apstrKamokuTbl(0,xIdx)%>'><%=apstrKamokuTbl(1,xIdx)%></option>
					     <%end if%>	
					  <%next%>
					</select>
				</td>
				<td ALIGN="right">
					<input type='text' name='txtHinmoku' style='WIDTH:100%;' value='<%=apstrMeisaiTbl(1,xRowIdx)%>' <%=xDisable%> maxlength="100">
				</td>		
				<td  ALIGN="right">
					<input type='text' name='txtSuryo' style='WIDTH:100%;text-align:right;' maxlength="7"
					       value='<%=formatnumber(apstrMeisaiTbl(2,xRowIdx),0,-1,0,-1)%>' <%=xDisable%> onblur="afChkSuryo(this)">
				</td>
				<td ALIGN="right">
					<input type='text' name='txtKingaku' style='WIDTH:100%;text-align:right;' maxlength="10"
					 value='<%=formatnumber(apstrMeisaiTbl(3,xRowIdx),0,-1,0,-1)%>' <%=xDisable%> onblur="afChkKingaku(this)">
				</td>
				<td align="center">
					<input type="checkbox" name="chkDel<%=xRowIdx%>" value="1" <%=xDisable%>  
					       onclick='asjRowDisable(<%=xRowIdx%>,this.checked);asjReCompute();'>
				</td>
				
			</tr>	
		
		<% next %>
	
		<input type="hidden" name="hidRowCount" value=<%=apintMeisaiCnt%>>
		
		<% '既に99行→明細追加ボタン押下不可
		if apintMeisaiCnt >= 99 then
			xDisable = "Disabled"
		end if 
		%>
	<%end if%>

	</table>
	<table WIDTH="900px"  ALIGN="center" BORDER="0">
		<tr><td  ALIGN="center" HEIGHT="40px" valign="middle">
			<input type="button" name="btnTsuika" style="width:100px;" value="明細追加" onclick="asInsertRow();" <%=xDisable%>>
		</td></tr>	
	</table>
	
	<input type="hidden" name="hidPhase"    value="1">
	<input type="hidden" name="hidTenpoCd"  value="<%=request("hidTenpoCd")%>">
	<input type="hidden" name="hidShinki"   value="<%=apintShinkiFlg%>">
	<input type="hidden" name="hidDenpyoNo" value="<%=request("hidDenpyoNo") %>">
	<input type="hidden" name="hidDate"     value="<%=request("hidDate") %>">
	<input type="hidden" name="hidShimeFlg" value="<%=request("hidShimeFlg")%>">
	<input type="hidden" name="hidKakuteiFlg" value="<%=request("hidKakuteiFlg")%>">
	
	<!--Headerより-->
	<input type="hidden" name="hidKounyuSaki">
	<input type="hidden" name="hidDateY">
	<input type="hidden" name="hidDateM">
	<input type="hidden" name="hidDateD">
	
	</form>

	</body>
	</html>

	
<%'JAVA SCRIPT
call cfChgStrToNum
call cfFormatNumber
%>

<script language="javascript">
<!--	

<% 
call csFuncIsBlank 
call csFuncChkLength
call csFuncToHankaku
call csFuncIsNumeric2

%>


//明細行追加
function asInsertRow(){

	var xtable = window.document.getElementById("Meisaitbl");
	
	//行追加
	var xRow_count = xtable.rows.length;
	var xTr = xtable.insertRow(xRow_count);

	//列追加
	//--科目セレクトボックス
	var xTd = xTr.insertCell(0); 
	var xStr
	xStr = "<select size='1' name='selKamoku' style='WIDTH:100%;'>";
    <%for xIdx = 0 to ubound(apstrKamokuTbl,2)%>
		xStr = xStr + "<option value='<%=apstrKamokuTbl(0,xIdx)%>'><%=apstrKamokuTbl(1,xIdx)%></option>";
    <%next%>
	xStr = xStr + "</select>"; 
	xTd.innerHTML = xStr;
	
	//--品目テキストボックス
	var xTd = xTr.insertCell(1); 
	xTd.innerHTML = "<input type='text' name='txtHinmoku' style='WIDTH:100%;' maxlength='100'>";

	//--数量テキストボックス
	var xTd = xTr.insertCell(2); 
	xTd.innerHTML = "<input type='text' name='txtSuryo' style='WIDTH:100%;text-align:right;' onblur='afChkSuryo(this)' maxlength='7'>";
	
	//--購入金額テキストボックス
	var xTd = xTr.insertCell(3); 
	xTd.innerHTML = "<input type='text' name='txtKingaku' style='WIDTH:100%;text-align:right;' onblur='afChkKingaku(this)' maxlength='10'>";
	
	//--削除チェックボックス
	var xTd = xTr.insertCell(4); 
	xTd.bgcolor = "<%= GF_TABLE_FIELD %>";
	xTd.align = "center";
	xTd.innerHTML = "<input type='checkbox' name='chkDel" + frmMeisai.hidRowCount.value + "' value='1' onclick='asjRowDisable(" + frmMeisai.hidRowCount.value + ",this.checked);asjReCompute();'>";

	frmMeisai.hidRowCount.value = eval(frmMeisai.hidRowCount.value) + 1;
	
	//99行→明細追加ボタン押下不可
	if (frmMeisai.hidRowCount.value >= 99) {
	    frmMeisai.btnTsuika.setAttribute("disabled", true);
	} 
}

//更新前の入力チェック
function afjMeisaiChk(){

	var xFlg = 0
	
	if (frmMeisai.hidRowCount.value==0){
		alert("登録対象の明細がありません");
		return false;
	}	

	//複数行の場合
	if (frmMeisai.hidRowCount.value != 1 ){
	
		for (xIdx = 0; xIdx < frmMeisai.hidRowCount.value; xIdx++) {
			//削除時以外
			if (frmMeisai.elements['chkDel'+xIdx].checked==false){
				
				//品目
				if (csFuncIsBlank(frmMeisai.txtHinmoku[xIdx],"品目")==false){return false};
				if (csFuncChkLength(frmMeisai.txtHinmoku[xIdx],60)==false){return false};
				
				//数量
				if (csFuncIsBlank(frmMeisai.txtSuryo[xIdx],"数量")==false){return false};	
				if (afChkNumber(frmMeisai.txtSuryo[xIdx])==false){return false};
				if (csFuncIsNumeric2(frmMeisai.txtSuryo[xIdx],6,0)==false){return false};
				
				//金額
				if (csFuncIsBlank(frmMeisai.txtKingaku[xIdx],"金額")==false){return false};
				if (afChkNumber(frmMeisai.txtKingaku[xIdx])==false){return false};
				if (csFuncIsNumeric2(frmMeisai.txtKingaku[xIdx],8,0)==false){return false;}
				
				xFlg = 1
			}
		}
	}else{
	
	//1行の場合
		if (frmMeisai.elements['chkDel0'].checked==false){
		
			//品目
			if (csFuncIsBlank(frmMeisai.txtHinmoku,"品目")==false){return false};
			if (csFuncChkLength(frmMeisai.txtHinmoku,60)==false){return false};
			//数量	
			if (csFuncIsBlank(frmMeisai.txtSuryo,"数量")==false){return false};			
			if (afChkNumber(frmMeisai.txtSuryo)==false){return false};
			if (csFuncIsNumeric2(frmMeisai.txtSuryo,6,0)==false){return false};
			//金額
			if (csFuncIsBlank(frmMeisai.txtKingaku,"金額")==false){return false};
			if (afChkNumber(frmMeisai.txtKingaku)==false){return false};
			if (csFuncIsNumeric2(frmMeisai.txtKingaku,8,0)==false){return false};
			
			xFlg = 1
		}
	}
	<% if apintShinkiFlg = 0 then %>
		//新規登録時→全部削除は不可
		if (xFlg == 0){
			alert("登録対象の明細がありません");
			return false;
		}
	<% end if %>
	
	return true;
}

//数量金額ロストフォーカス時
function afChkSuryo(vTextBox){
	//入力チェック
	if (vTextBox.value != ''){
		if (afChkNumber(vTextBox)==false){return false};
		if (csFuncIsNumeric2(vTextBox,6,0)==false){return false};
		cfFormatNumber(vTextBox,6,0,1,false);
	}
	return true;
}

//金額ロストフォーカス時
function afChkKingaku(vTextBox){
	
	//入力チェック
	if (vTextBox.value != ''){
		if (afChkNumber(vTextBox)==false){return false};
		if (csFuncIsNumeric2(vTextBox,8,0)==false){return false};
		cfFormatNumber(vTextBox,8,0,1,false);
	}
	
	//購入金額計、残高、再計算
	asjReCompute();

	return true;
}


//購入金額計、残高、再計算
function asjReCompute(){
	
	//変更前の値を変数に保存
	var xOldKinKei = cfChgStrToNum(parent.fraHeader_n.idKingakuKei.innerText);
	var xOldZandaka = cfChgStrToNum(parent.fraHeader_n.idZandaka.innerText);
	
	//購入金額計、再計算
	var xKinKei = 0;
	if (frmMeisai.hidRowCount.value != 1 ){
	
		//複数行時
		for (xIdx = 0; xIdx < frmMeisai.hidRowCount.value; xIdx++) {
			if (frmMeisai.txtKingaku[xIdx].value !='' && frmMeisai.elements['chkDel'+xIdx].checked ==false ){
				xKinKei = xKinKei + cfChgStrToNum(frmMeisai.txtKingaku[xIdx].value);
			}
		}
		parent.fraHeader_n.frmHeader.hidKingakuKei.value = xKinKei;
		cfFormatNumber(parent.fraHeader_n.frmHeader.hidKingakuKei,12,0,1,false);
		parent.fraHeader_n.idKingakuKei.innerText = parent.fraHeader_n.frmHeader.hidKingakuKei.value;
	}else{
	
		//一行のみ時
		if (frmMeisai.txtKingaku.value !='' && frmMeisai.elements['chkDel0'].checked == false){
			xKinKei = cfChgStrToNum(frmMeisai.txtKingaku.value);
			parent.fraHeader_n.idKingakuKei.innerText = frmMeisai.txtKingaku.value;
		}else{
			parent.fraHeader_n.idKingakuKei.innerText = '0';
		}
	}

	//現在残高、再計算
	parent.fraHeader_n.frmHeader.hidZandaka.value = (Math.round(xOldZandaka*100) - Math.round(xKinKei*100) + Math.round(xOldKinKei*100))/100;
	if (parent.fraHeader_n.frmHeader.hidZandaka.value<0){
		parent.fraHeader_n.idZandaka.color="red";
	}else{
		parent.fraHeader_n.idZandaka.color="black";
	}
	cfFormatNumber(parent.fraHeader_n.frmHeader.hidZandaka,12,0,1,false);
	parent.fraHeader_n.idZandaka.innerText = parent.fraHeader_n.frmHeader.hidZandaka.value;
}

//数値チェック
function afChkNumber(vTextBox){

	if (csFuncToHankaku(vTextBox)==false){return false;}
	var xTempNum = vTextBox.value; 
	vTextBox.value = cfChgStrToNum(vTextBox.value);
	if (vTextBox.value == 'null'){
		vTextBox.value = xTempNum;
		alert("正しい値を入力して下さい");
		vTextBox.focus();
		return false;
	}
	return true;
}

//削除チェックボックス押下時 → 各入力箇所をdisable false/true 切替
function asjRowDisable(vIdx,vBln){

	if (frmMeisai.hidRowCount.value == 1 ){ 
	
	    //一行のみ時
	    if (vBln){ 
	        frmMeisai.selKamoku.setAttribute("disabled", true);
	        frmMeisai.txtHinmoku.setAttribute("disabled", true);
	        frmMeisai.txtSuryo.setAttribute("disabled", true);
	        frmMeisai.txtKingaku.setAttribute("disabled", true);
	    }else{
	        frmMeisai.selKamoku.removeAttribute("disabled");
	        frmMeisai.txtHinmoku.removeAttribute("disabled");
	        frmMeisai.txtSuryo.removeAttribute("disabled");
	        frmMeisai.txtKingaku.removeAttribute("disabled");
	    }
	}else{
			
	    //複数行時
	    if (vBln){ 
	        frmMeisai.selKamoku[vIdx].setAttribute("disabled", true);
	        frmMeisai.txtHinmoku[vIdx].setAttribute("disabled", true);
	        frmMeisai.txtSuryo[vIdx].setAttribute("disabled", true);
	        frmMeisai.txtKingaku[vIdx].setAttribute("disabled", true);	
	    }else{
	        frmMeisai.selKamoku[vIdx].removeAttribute("disabled");
	        frmMeisai.txtHinmoku[vIdx].removeAttribute("disabled");
	        frmMeisai.txtSuryo[vIdx].removeAttribute("disabled");
	        frmMeisai.txtKingaku[vIdx].removeAttribute("disabled");	
	    }	
	}
}

//-->
</script>

<%	
end sub
%>

<%
function afChkShime()
'************************************************************************
'*  関数名　　: function afChkShime() 
'*  版数　　　: 001
'*  機能概要　: 最終締日より後の日にちかどうかチェック
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗 or 最終締日より前の日付
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  更新履歴　: 2008/12/03 Ver 8.11.13 店舗毎の締による修正 by 北原
'************************************************************************
Dim xSql
Dim xShimebi
Dim xCnt

afChkShime = false

	xSql = "select isnull(max(F_小口現金締F.締年月日),'0000/00/00') "
	xSql = xSql & "from F_小口現金締F "
	xSql = xSql & "where 企業CD=" & apintKigyoCd
	xSql = xSql & "  and 店舗CD=" & request("hidTenpoCd")
	
	'検索データの取得
	select case cfGetSearchData(xSql,xShimebi,false)
   
	case SQL_DATA_NONE
	'データ無し処理
		call asMsgHTML("検索対象データがありませんでした")
		exit function
	case SQL_NG
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afChkShime(n_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
		exit function
	case else
	
		'締済かどうかチェック
		if request("hidDateY") & "/" & right("0" & request("hidDateM"),2) & "/" & right("0" & request("hidDateD"),2) _
		   <= xShimebi then
			if right(xShimebi,2) = "99" then
				xShimebi = left(xShimebi,4) & "年" & mid(xShimebi,6,2) & "月末日"
			else
				xShimebi = left(xShimebi,4) & "年" & mid(xShimebi,6,2) & "月" & right(xShimebi,2) & "日"
			end if
		    
			call asMsgHTML("小口現金締済です。【" & xShimebi & "】以前の購入日での入力および修正はできません。")
			exit function 
		end if

	end select	

afChkShime = true

end function
%>

<%
function afDelDenpyo()
'************************************************************************
'*  関数名　　: function afDelDenpyo() 
'*  版数　　　: 001
'*  機能概要　: F_小口現金出金Fを一旦削除
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'************************************************************************
Dim xSql
Dim xShimebi
Dim xCnt

afDelDenpyo = false

	xSql = "delete from F_小口現金出金F "
	xSql = xSql & "where 企業CD=" & apintKigyoCd
	xSql = xSql & "  and 店舗CD=" & request("hidTenpoCd")
	xSql = xSql & "  and 年月日='" & request("hidDate") & "'"
	xSql = xSql & "  and 伝票番号=" & request("hidDenpyoNo")
	
	objConn.EXECUTE xSql
   
	if err <> 0 then
	'エラー
		call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afDelDenpyo(n_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
		exit function
	end if
	
afDelDenpyo = true

end function
%>

<%
function afInsDenpyo()
'************************************************************************
'*  関数名　　: function afInsDenpyo() 
'*  版数　　　: 001
'*  機能概要　: F_小口現金出金Fの登録
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  更新履歴　: 2008/11/12 Ver 8.11.13 確定フラグの追加 by 北原
'************************************************************************
Dim xSql
Dim xShimebi
Dim xCnt
Dim xDenpyoNo
Dim xIdx
Dim xGyoNo
Dim xKamoku
Dim xHinmoku
Dim xSuryo
Dim xKingaku
Dim xSakujoFlg 

on error resume next

afInsDenpyo = false

	'伝票番号取得
	if apintShinkiFlg = 0 then
		
		'新規登録時
		xSql = "select isnull(max(伝票番号),0) from F_小口現金出金F "
		xSql = xSql & "where 企業CD=" & apintKigyoCd
		xSql = xSql & "  and 店舗CD=" & request("hidTenpoCd")
	
		select case cfGetSearchData(xSql,xDenpyoNo,false)
			case SQL_DATA_NONE
		'データ無し処理
			call asMsgHTML("検索対象データがありませんでした")
			exit function
			
		case SQL_NG
		'エラー
			call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
		call csOutputLogTxt(err.number, "afInsDenpyo(n_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
			exit function
			
		case else
			'伝票番号=MAX + 1
			xDenpyoNo = ccur(xDenpyoNo) + 1
		end select
	else
	
		'更新時→そのまま
		xDenpyoNo = request("hidDenpyoNo")
	end if
	
	xKamoku = split(request("selKamoku"),", ")
	xHinmoku = split(request("txtHinmoku"),", ")
	xSuryo = split(request("txtSuryo"),", ")
	xKingaku = split(request("txtKingaku"),", ")
	
	'行数分ループ
	xGyoNo = 1
	for xIdx = 0 to ccur(request("hidRowCount"))-1

		'削除がチェックされている行以外insert
		if request("chkDel" & xIdx) <> "1" then   
	
			xSql = "insert into F_小口現金出金F ("
			xSql = xSql & "企業CD,店舗CD,年月日,伝票番号,行番号,品目,購入先名,科目CD,"
			xSql = xSql & "数量,金額,確定ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付"
			xSql = xSql & ") values ("
			xSql = xSql & apintKigyoCd & "," & request("hidTenpoCd") & ","
			xSql = xSql & "'" & request("hidDateY") & "/" & right("0" & request("hidDateM"),2) & "/" & right("0" & request("hidDateD"),2) & "',"
			xSql = xSql & xDenpyoNo & "," & xGyoNo & ",'" & xHinmoku(xIdx) & "',"
			xSql = xSql & "'" & request("hidKounyuSaki") & "'," & xKamoku(xIdx) & "," 
			xSql = xSql & ccur(xSuryo(xIdx)) & "," & ccur(xKingaku(xIdx))  & "," & request("hidKakuteiFlg") & ",'" 
			xSql = xSql & Session("LogonID") & "','" & cfSetDatetime() & "')"
		
			objConn.EXECUTE xSql
   
			if err <> 0 then
			'エラー
				call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
				call csOutputLogTxt(err.number, "afInsDenpyo(n_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
				exit function
			end if
		
			xGyoNo = xGyoNo + 1
			
		end if
	next 

	'全部削除で更新した場合
	if xGyoNo = 1 then
	
		'科目CD=0の空ﾚｺｰﾄﾞを登録
		xSql = "insert into F_小口現金出金F ("
		xSql = xSql & "企業CD,店舗CD,年月日,伝票番号,行番号,品目,購入先名,科目CD,"
		xSql = xSql & "数量,金額,確定ﾌﾗｸﾞ,ﾕｰｻﾞID,更新日付"
		xSql = xSql & ") values ("
		xSql = xSql & apintKigyoCd & "," & request("hidTenpoCd") & ","
		xSql = xSql & "'" & request("hidDateY") & "/" & right("0" & request("hidDateM"),2) & "/" & right("0" & request("hidDateD"),2) & "',"
		xSql = xSql & xDenpyoNo & ",0,'','" & request("hidKounyuSaki") & "',0,0,0," & request("hidKakuteiFlg") & ",'"
		xSql = xSql & Session("LogonID") & "','" & cfSetDatetime() & "')"
		
		objConn.EXECUTE xSql
   
		if err <> 0 then
		'エラー
			call asMsgHTML("データベースエラー(管理者に問い合わせてください)")
			call csOutputLogTxt(err.number, "afInsDenpyo(n_meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gff130")
			exit function
		end if
	
	end if

	call asMsgHTML("更新が正常に終了しました")

afInsDenpyo = true

end function
%>

<%
Sub asMsgHTML(vErrMsg)
'************************************************************************
'*  関数名　　: Sub asMsgHTML() 
'*  機能概要　: DBエラー時 or 更新後のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/03/06 Ver 8.3.6 新規作成 by 大庭
'*  　　　　　: Rev 22.1.4 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
'************************************************************************

	'HTML作成
%>
	<body onload="frmCommand.submit();"onUnload="parent.opener.parent.fraCommand.asjClkSearch();CommandKakuteiOK();">

	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="80%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong><%=vErrMsg%><strong></font>
	</td></tr>
	</table>
	</center>
	<form action="n_command.asp" method="post" name="frmCommand" target="fraCommand_n">
		<input type="hidden" name="hidKoushinFlg" value="1">
	</form>

	</body>
	</html>

<%
end sub
%>