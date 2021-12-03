<%@ Language=VBScript %>
<% Option Explicit %>
<% 
'************************************************************************
'*  ファイル名  : meisai.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2001/02/21 Ver 001 版数を001とする  by 山本
'*              : 2008/03/19 支払日・支払先名のﾃﾞﾌｫﾙﾄ値を設定・自社仕入先CDでのソート機能追加 by 大庭
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No23 by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
	Dim xSQL            'SQL文
	Dim aglngIdx		'ループカウンタ
    Dim agstrHattyubi   '発注日　
    Dim aglngKigyoCd    '企業コード
    Dim agintRcdNum     '表示件数
    Dim agstrTblData()
    Dim agintKensakuHoukou  '検索方向
	Dim aglngDataTotal      '検索データトータル件数
	Dim xResultFlg			'検索結果フラグ
    Dim agintSelectKigyo    '第一画面での選択企業
    Dim agChkflg            'チェックボックスの選択フラグ
    Dim agintMeisaiCnt      'レコードカウント
    Dim xKingakuKei         '合計金額(初期表示用)
	dim agstrErrMsg			'エラーメッセージ
	Dim agstrPrtCombo(0,1)            '親コンボ用配列
	
	Dim agstrCldComboHouhou(2,7)     '子コンボ用配列(支払方法)
	Dim agstrCldComboMankiY(2,3)     '子コンボ用配列(手形満期日年)
	Dim agstrCldComboMankiM(2,12)    '子コンボ用配列(手形満期日月)
	Dim agstrCldComboMankiD(2,31)    '子コンボ用配列(手形満期日日)
   
   '企業コード
    aglngKigyoCd=Session("wk_ComCD")
	agstrErrMsg=""
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Buying_STYLESHEET %>">

<script language="javascript">
<!--

	history.forward(); 
	
<%'
'************************************************************************
'*  JS関数名    : afOnBlurTxtKingaku
'*  機能概要    : 支払金額のフォーカスロスト時処理
'*  引数        : vObj   : 支払金額テキスト
'*              : vIdx   : インデックス
'*  備考        : 
'************************************************************************
%>
function afOnBlurTxtKingaku(vObj, vIdx) {
    if (!asBlankChk("txtKingaku" + vIdx, "selShiharaiMethod" + vIdx)) {
        if (vObj.dataset) {
            vObj.value = vObj.dataset.initial;
        } else {
            vObj.value = vObj.getAttribute("data-initial");
        }
        return false;
    }
    if (!cfFormatNumber(vObj,9,0,1,true)) {
        if (vObj.dataset) {
            vObj.value = vObj.dataset.initial;
        } else {
            vObj.value = vObj.getAttribute("data-initial");
        }
        return false;
    }
    asCalcuKei("txtKingaku" + vIdx, "selShiharaiMethod" + vIdx);
    return true;
}
<%'
'************************************************************************
'*  JS関数名    : afOnBlurTxtTegataNo
'*  機能概要    : 手形番号のフォーカスロスト時処理
'*  引数        : vObj   : 手形番号テキスト
'*              : vIdx   : インデックス
'*  備考        : 
'************************************************************************
%>
function afOnBlurTxtTegataNo(vObj, vIdx) {
    if (!asTegataNoChk("txtTegataNo" + vIdx, "selShiharaiMethod" + vIdx)) {
        if (vObj.dataset) {
            vObj.value = vObj.dataset.initial;
        } else {
            vObj.value = vObj.getAttribute("data-initial");
        }
        return false;
    }
    return true;
}




	//支払金額のブランクチェック
    function asBlankChk(xName,xNameKey)
    {
		if (document.frmMeisai.elements[xNameKey].selectedIndex != -1){
				
			<% csIsBlank "document.frmMeisai.elements[xName]","支払金額" %>
		}
	
		if (document.frmMeisai.elements[xName].value != ""){	
			return true;
		}
	}
    
    //手形番号入力チェック
    function asTegataNoChk(xName,xNameKey)
    {
		if (document.frmMeisai.elements[xNameKey].selectedIndex != -1){
				
			<% csIsCode "document.frmMeisai.elements[xName]" %>     
		}
	
		if (document.frmMeisai.elements[xName].value != ""){	
			return true;
		}
	}
    
    //手形満期日・手形No.入力チェック
    function asChkShiharai(xName,xNameMe)
	{
		
		if (document.frmMeisai.elements[xName].selectedIndex != -1){
			//指定のコントロールの支払方法が手形以外のとき
			if(document.frmMeisai.elements[xName].selectedIndex != 3){
				//変更しようとしたコントロール(年月等)の値をリセット
						//テキストの値が空白以外のときメッセージ
						if (document.frmMeisai.elements[xNameMe].value != ""){
							alert("支払方法が手形の場合しか設定できません")
						}
						//コントロールのタイプがテキストの場合空白を送る
						if (document.frmMeisai.elements[xNameMe].type == "text"){
							document.frmMeisai.elements[xNameMe].value = "";
							}
						//テキスト以外のときは"選択なし"を選択
						else{
							
							document.frmMeisai.elements[xNameMe].value = "NOSELECT";
							}
						return false;
					}
		}
		return true;
	}

	//検索部合計金額セット
	function asCalcuKei(apName,apNameKey)
	{	
		var xCnt = 0;
		var xKei = 0;
		var xName;
		
		for (var i = 0; i < 7; i++){
			xName="txtKingaku" + i;
			if (typeof(document.frmMeisai.elements[xName]) != "undefined"){
				if (document.frmMeisai.elements[xName].value!=""){
					xKei += cfChgStrToNum(document.frmMeisai.elements[xName].value);
				}
			}
		}
		//桁数チェック
		if (document.frmMeisai.elements[apNameKey].selectedIndex != -1){
    		if(String(xKei).length > 9){
				parent.fraKensaku.tdGokeiKin.color="red";
				}
				else{
				parent.fraKensaku.tdGokeiKin.color="black";
				}
			}
		//カンマ編集
			parent.fraKensaku.tdGokeiKin.innerText = cfChgNumToStr(xKei,1);
			document.frmMeisai.hidGoukeiKingaku.value = xKei;
	}

	//金額合計金額セット(初期表示時)
	function asDispKei(xKei)
	{
		if (xKei==null){
			parent.fraKensaku.tdGokeiKin.innerText = 0;
			document.frmMeisai.hidGoukeiKingaku.value = 0;
			return false;
		}
		parent.fraKensaku.tdGokeiKin.innerText = cfChgNumToStr(xKei,1);
		document.frmMeisai.hidGoukeiKingaku.value = xKei	
		return true;
	}
	
//-->
</script>

</head>
<%
	call cfFormatNumber
	'メイン
	call Main
	
sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'明細表示
	call MeisaiHTML

End sub
%>

<%
Sub MeisaiHTML()
'************************************************************************
'*  関数名　　: Sub MeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
dim i
dim apstrData    
dim xFlg
dim xArray
dim xSQL
    '更新時
    if request("hidPhase") = 0 then
    
		xSQL = " SELECT K_支払伝票MF.支払方法, K_支払伝票MF.支払金額, K_支払伝票MF.手形番号," & _
		       " K_支払伝票MF.手形満期日" & _
		       " FROM K_支払伝票MF" & _
		       " Where 企業CD=" & aglngKigyoCd & _
		       " AND 伝票番号=" & request("hidDenpyouNo") & _
			   " ORDER BY 行番号"
		'検索データの取得
		xResultFlg = cfMkArraySearchData(xSQL,aglngDataTotal,agstrTblData,true)
	'新規登録時
	else
		xResultFlg = SQL_SUCCESS
		aglngDataTotal = 0
	end if
	
	select case xResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'検索データ総数設定
		aglngDataTotal = 0
		agstrErrMsg="検索データはありませんでした"
		call asDatanone_HTML
		exit sub
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "MeisaiHTML(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gkf080")
		agstrErrMsg = "データベースエラー(管理者に問い合わせてください)"
		call asErrorHTML
		exit sub
	case else
		
		'更新時
		if request("hidPhase") = 0 then
			
			'合計金額の取得
			xKingakuKei=0
			for i = 0 to ubound(agstrTblData,2)
				xKingakuKei = clng(xKingakuKei) + clng(agstrTblData(1,i))	
			next
			'SQL作成
			xSQL = "SELECT 買掛締年月日 FROM S_買掛締F" & _
				   " WHERE 企業CD=" & aglngKigyoCd & _
				   " AND 仕入先CD=" & request("hidShiharaiCd") & _
				   " AND 買掛締年月日>='" & request("hidShiharaibi") & "'"
			if cfGetSearchData(xSQL,apstrData,true) <> SQL_SUCCESS then 
					'コンボ作成
					'call asCreateConbo	'-- 使用しなくなったので消します 2001/04/27 by Shido.
					
					'S_買掛仮締Fもチェック 2012/01/16
					xSQL = "SELECT 買掛締年月日 FROM S_買掛仮締F" & _
						   " WHERE 企業CD=" & aglngKigyoCd & _
						   " AND 仕入先CD=" & request("hidShiharaiCd") & _
						   " AND 買掛締年月日>='" & request("hidShiharaibi") & "'"
					if cfGetSearchData(xSQL,apstrData,true) <> SQL_SUCCESS then 
						'検索結果HTML
						call KekkaTbl
					else
						'検索結果HTML
						call KekkaTbl_Disable				
					end if
			else	
					'検索結果HTML
					call KekkaTbl_Disable
		    end if
		'新規登録時
		else
			'各コンボ作成
			'call asCreateConbo	'-- 使用しなくなったので消します 2001/04/27 by Shido.
			'検索結果HTML
			call KekkaTbl
		end if
	end select	
End sub
%>


<%
Sub asCreateConbo()
'************************************************************************
'*  関数名　　: Sub asCreateConbo() 
'*  版数　　　: 001
'*  機能概要　: コンボボックス作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
dim i
			'*******************子コンボ配列作成(支払方法)********************
			for i=0 to 6	
				'バリュー
					agstrCldComboHouhou(0,i) = i    '子コンボ用配列(支払方法)
				'名称
				select case i
					case 0
						agstrCldComboHouhou(1,i) = "振込"
					case 1
						agstrCldComboHouhou(1,i) = "現金"
					case 2
						agstrCldComboHouhou(1,i) = "小切手"
					case 3
						agstrCldComboHouhou(1,i) = "手形"
					case 4
						agstrCldComboHouhou(1,i) = "相殺"
					case 5
						agstrCldComboHouhou(1,i) = "値引"
					case 6
						agstrCldComboHouhou(1,i) = "手数料"
				end select
			
			next	
			
			'*******************子コンボ配列作成(手形満期日(年))********************	
					'バリュー
					agstrCldComboMankiY(0,0) = "NOSELECT"
					agstrCldComboMankiY(0,1) = DatePart("yyyy",dateadd("yyyy",-1,now))
					agstrCldComboMankiY(0,2) = DatePart("yyyy",now)
					agstrCldComboMankiY(0,3) = DatePart("yyyy",dateadd("yyyy",1,now))
					'名称
					agstrCldComboMankiY(1,0) = ""
					agstrCldComboMankiY(1,1) = DatePart("yyyy",dateadd("yyyy",-1,now))
					agstrCldComboMankiY(1,2) = DatePart("yyyy",now)
					agstrCldComboMankiY(1,3) = DatePart("yyyy",dateadd("yyyy",1,now))

			'*******************子コンボ配列作成(手形満期日(月))********************	
			for i = 0 to 12
				if i=0 then
					'バリュー
					agstrCldComboMankiM(0,i) = "NOSELECT"
					'名称
					agstrCldComboMankiM(1,i) = ""
				else
					'バリュー
					agstrCldComboMankiM(0,i) = i
					'名称
					agstrCldComboMankiM(1,i) = i
				end if
			next
			
			'*******************子コンボ配列作成(手形満期日(日))********************	
			for i = 0 to 31
				if i=0 then
					'バリュー
					agstrCldComboMankiD(0,i) = "NOSELECT"
					'名称
					agstrCldComboMankiD(1,i) = ""
				else
					'バリュー
					agstrCldComboMankiD(0,i) = i
					'名称
					agstrCldComboMankiD(1,i) = i
				end if
			next
			
				'コンボ作成関数呼び出し
				call asSelsetScript(agstrCldComboHouhou,agstrCldComboMankiY,agstrCldComboMankiM,agstrCldComboMankiD)
end sub				
%>

<%
Sub KekkaTbl()
'************************************************************************
'*  関数名      : Sub KekkaTbl() 
'*  機能概要    : 検索結果のテーブルHTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/02/21 Ver 001 版数を001とする  by 山本
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No23 by 吉村
'************************************************************************

dim apstrHtmlStr(6)
dim apIndex
dim apCntByShido		'カウンタ 2001/04/26 By Shido.
agintMeisaiCnt = cint(0)

	%>
	<body onload="asDispKei(<%=xKingakuKei%>);">
	<form action="koushin.asp" method="post" name="frmMeisai" target="KoushinWin">
	
	<input type="hidden" name="hidLastKoushinbi">
	<input type="hidden" name="hidSort" value="<%=request("hidSort")%>">
	<input type="hidden" name="hidLastShiharaiCd" value="<%=request("hidLastShiharaiCd")%>">	
	
	<%
	'更新か新規かの判定フラグ設定　0:更新　1:新規 99:未入力
	for apIndex = 0 to 6
		if apIndex < aglngDataTotal then
	%>
		<input type="hidden" name="hidKoushinFlg<%=apIndex%>" value="0">
	<%
		else
	%>
		<input type="hidden" name="hidKoushinFlg<%=apIndex%>" value="99">
	<%
		end if
	%>
		<input type="hidden" name="hidGyoNo<%=apIndex%>" value="<%=apIndex + 1%>">
	<%
	next
	%>
	<input type="hidden" name="hidGoukeiKingaku">
	<input type="hidden" name="hidShiharaibi" value="<%=request("hidShiharaibi")%>">
	<input type="hidden" name="hidShiharaiCd" value="<%=request("hidShiharaiCd")%>" >
	<input type="hidden" name="hidDenpyouNo" value="<%=request("hidDenpyouNo")%>" >
	<input type="hidden" name="hidMeisaiCnt">
	<input type="hidden" name="hidPhase" value="<%=request("hidPhase")%>">
	<table ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = Buying_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = Buying_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = Buying_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td noWrap width="100px" height="26px" bgcolor=<% =Buying_TABLE_TITLE %> ALIGN="center"><font color="white">支払方法</font></td>
			<td noWrap width="100px" height="26px" bgcolor=<% = Buying_TABLE_TITLE %> ALIGN="center"><font color="white">支払金額</font></td>
			<td noWrap width="100px" height="26px" bgcolor=<% = Buying_TABLE_TITLE %> ALIGN="center"><font color="white">手形番号</font></td>
			<td noWrap width="250px" height="26px" bgcolor=<% = Buying_TABLE_TITLE %> ALIGN="center"><font color="white">手形満期日</font></td>
		</tr>
<%
'---- 新規登録時は表示しない　2001/04/26 By Shido.
if request("hidPhase") = 0 then
'---------------------------------------- ここまで　2001/04/26 By Shido.
		for aglngIdx = 0 to 6
%>
			<tr>
				<td noWrap height="26px" bgcolor=<% = Buying_TABLE_FIELD %> ALIGN="center">
				<%
				'更新時
				if cint(aglngDataTotal) > aglngIdx then
					%>
					<!--支払方法-->
					<select name="selShiharaiMethod<%=aglngIdx%>" style="HEIGHT: 22px; WIDTH:100%">
					<%
					Erase apstrHtmlStr
					apstrHtmlStr(cint(agstrTblData(0,aglngIdx))) = "selected"
					%>		
					<option <%=apstrHtmlStr(0)%> value="0">振込</option>
					<option <%=apstrHtmlStr(1)%> value="1">現金</option>
					<option <%=apstrHtmlStr(2)%> value="2">小切手</option>
					<option <%=apstrHtmlStr(3)%> value="3">手形</option>
					<option <%=apstrHtmlStr(4)%> value="4">相殺</option>
					<option <%=apstrHtmlStr(5)%> value="5">値引</option>
					<option <%=apstrHtmlStr(6)%> value="6">手数料</option>
					</select></td><div id="divHouhou"></div>
				<%	'------------- ここから 2001/04/26 By Shido.
				else
					%>
					<!--支払方法-->
					<div id="divHouhou">　</div></td>
					<%'--------------- ここまで 2001/04/26 By Shido.
				end if
				%>				
				<!--支払金額-->
				<td noWrap height="26px" bgcolor=<% = Buying_TABLE_FIELD %> ALIGN="right">
				<%
				'更新時
				if request("hidPhase") = 0 then
					if cint(aglngDataTotal) > aglngIdx then
					%>
						<input type="text" style="text-align:right;WIDTH:100%" name="txtKingaku<%=aglngIdx%>" maxlength="12"
						value="<%= formatnumber(agstrTblData(1,aglngIdx),0,-1,0,-1) %>" onfocus="txtKingaku<%=aglngIdx%>.focus();"
						data-initial="<%= formatnumber(agstrTblData(1,aglngIdx),0,-1,0,-1) %>"
						onblur="afOnBlurTxtKingaku(this, <%=aglngIdx%>)"></td>
						<div id="divKingaku"></div>
					<%
					else
					%>
						<div id="divKingaku">　</div></td>
					<%
					end if				
				else
				'新規登録時	
					%>
						<input type="text" style="text-align:right;WIDTH:100%"
						 name="txtKingaku<%=aglngIdx%>"  maxlength="12" onfocus="txtKingaku<%=aglngIdx%>.focus();"
						 data-initial=""
						 onblur="afOnBlurTxtKingaku(this, <%=aglngIdx%>)"></td>
					<%
				end if
				%>
				<!--手形番号-->
				<td noWrap height="26px" bgcolor=<% = Buying_TABLE_FIELD %> ALIGN="right">
				<%
				'更新時
				if request("hidPhase") = 0 then
					if cint(aglngDataTotal) > aglngIdx then
					%>
						<input type="text" style="text-align:right;WIDTH:100%"  value="<% = agstrTblData(2,aglngIdx) %>" maxlength="8"
						 id=text2 name=txtTegataNo<%=aglngIdx%> 
						 onkeyup = "asChkShiharai('selShiharaiMethod<%= aglngIdx%>','txtTegataNo<%=aglngIdx%>');"
						 onfocus="txtTegataNo<%=aglngIdx%>.focus();"
						 data-initial="<%= agstrTblData(2,aglngIdx) %>"
						 onblur="afOnBlurTxtTegataNo(this, <%=aglngIdx%>)"></td>
						<div id="divBango"></div>
					<%
					else
					%>
						<div id="divBango">　</div></td>
					<%
					end if				
				'新規登録時
				else
					%>
						<input type="text" style="text-align:right;WIDTH:100%" maxlength="8"
						 id=text2 name=txtTegataNo<%=aglngIdx%> 
						 onkeyup = "asChkShiharai('selShiharaiMethod<%= aglngIdx%>','txtTegataNo<%=aglngIdx%>');"
						 onfocus="txtTegataNo<%=aglngIdx%>.focus();"
						 data-initial=""
						 onblur="afOnBlurTxtTegataNo(this, <%=aglngIdx%>)"></td>
				<%
				end if
				%>
				<!--手形満期日-->
				<td noWrap height="26px" bgcolor=<% = Buying_TABLE_FIELD %> ALIGN="left">
			    <!--手形満期日セット-->
				<%
					call asSetManki()
				%>
			</tr>
<%
		next
		'存在データの件数
		agintMeisaiCnt = cint(aglngDataTotal)
%>
	</table align=center>
<%'------------- ここから 2001/04/26 By Shido.
else
'新規登録時
	for apCntByShido = 0 to 6%>
	<tr>
	<!--支払方法-->
	<td noWrap height="26px" bgcolor=<% = Buying_TABLE_FIELD %> ALIGN="center">
	<div id="divHouhou">　</div></td>
	<!--支払金額-->
	<td noWrap height="26px" bgcolor=<% = Buying_TABLE_FIELD %> ALIGN="right">
	<div id="divKingaku">　</div></td>
	<!--手形番号-->
	<td noWrap height="26px" bgcolor=<% = Buying_TABLE_FIELD %> ALIGN="right">
	<div id="divBango">　</div></td>
	<!--手形満期日-->
	<td noWrap height="26px" bgcolor=<% = Buying_TABLE_FIELD %> ALIGN="left">
	<div id="divMankibi">　</div></td>
	</tr>
	<%next
	'存在データの件数
	agintMeisaiCnt = cint(aglngDataTotal)%>
	</table align=center><%
end if
'--------------- ここまで 2001/04/26 By Shido.%>
	<DIV id=divMeisai>
	<p>
	<table width=100%>
	<tr><td align="center">
	<%
	if cint(aglngDataTotal) = 7 then
	%>
		<input type="button" style="width:80px" value="明細追加" disabled
		 id=button1 name=btnTuika>
	<%
	else	
	'------------------------- 2001/04/26 By Shido.%>
		<input type="button" style="width:80px" value="明細追加" name=btnTuika
		onclick="GyoTuika();">
	<%'--------------- ここまで 2001/04/26 By Shido.
	end if
	%>
	</td></tr>
	</FORM>
	</table>
	<%'------------------------- 2001/04/26 By Shido.
	call asShinkiTuikaJscript()
	'--------------- ここまで 2001/04/26 By Shido.%>
    </body>
<%

end sub
%>

<%
Sub asSetManki()
'************************************************************************
'*  関数名　　: Sub asSetManki() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の手形満期日データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
	dim apstrYear_First		'年始め
	dim apstrYear_Last		'年終わり
    dim apstrYear_Now       '現在の年
    dim apstrMonth_Now      '現在の月
    dim apstrDay_Now        '現在の日
	dim apIdx
	dim apYear
	dim apMonth
	dim apDay
	
	'年月日セット
	apstrYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	apstrYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
    
	if cint(aglngDataTotal) > aglngIdx then
		if isnull(agstrTblData(3,aglngIdx)) then
			apstrYear_Now = ""
			apstrMonth_Now = ""
			apstrDay_Now = ""
		else
			apstrYear_Now = left(cstr(agstrTblData(3,aglngIdx)),4)
			apstrMonth_Now = mid(cstr(agstrTblData(3,aglngIdx)),6,2)
			apstrDay_Now = right(cstr(agstrTblData(3,aglngIdx)),2)
		end if
    end if

	'更新時
	if request("hidPhase") = 0 then	
		if cint(aglngDataTotal) > aglngIdx then
			%>
			<select size="1" id="Mankibi_Year" name="selMankibi_Year<%=aglngIdx%>" style="HEIGHT: 22px; WIDTH: 60px"
			onchange="asChkShiharai('selShiharaiMethod<%= aglngIdx%>','selMankibi_Year<%= aglngIdx%>');">
			<%
			for apIdx = cint(apstrYear_First)-1 to  apstrYear_Last
					'支払方法で入力制御をしているため,初期表示をすべて選択なしとし、
					'以下の条件判断で入力してもよいものだけ再セットする
					if apIdx=cint(apstrYear_First)-1 then  '0行目
						%>
						<option selected value="NOSELECT"></option>	
					    <%
					else
							if apstrYear_Now = "" then
								apYear = 99999999
							else
								apYear = apstrYear_Now
							end if
							'日時が一致したとき
							if apIdx = clng(apYear) then
								'支払方法が手形のときは対象日時を選択
								if cint(agstrTblData(0,aglngIdx)) = 3 then
									%>
								    <option selected value="<%=apIdx%>" name="ShiharaiY(<%=aglngIdx%>)" ><%=apIdx%></option>
									<%
								'手形でない場合は初期表示(選択なし)のまま
								else
									%>        
								    <option value="<%=apIdx%>" name="ShiharaiY(<%=aglngIdx%>)"><%=apIdx%></option>
									<%
								end if					
							else
								%>        
								<option value="<%=apIdx%>" name="ShiharaiY(<%=aglngIdx%>)"><%=apIdx%></option>
								<%
							end if
						'end if
					end if
			next 
			%></select><label>年</label><%
		'------------------------- 2001/04/26 By Shido.
		else
			%><div id="divMankibi">　</div></td><%
		'--------------- ここまで 2001/04/26 By Shido.
		end if	
	end if	
	
	'月セット

	'更新時
	if request("hidPhase") = 0 then	
		if cint(aglngDataTotal) > aglngIdx then
			%>
			<select size="1" id="Mankibi_Month" name="selMankibi_Month<%=aglngIdx%>" style="HEIGHT: 22px; WIDTH: 40px"
			onchange="asChkShiharai('selShiharaiMethod<%= aglngIdx%>','selMankibi_Month<%=aglngIdx%>');">
			<%
			for apIdx = 0 to 12
					if cint(apIdx) = 0 then
						%>
						<option selected value="NOSELECT"></option>	
					    <%
					else
							if apstrMonth_Now = "" then
								apMonth = 99
							else
								apMonth = apstrMonth_Now
							end if
							
							if apIdx = cint(apMonth) then
								if cint(agstrTblData(0,aglngIdx)) = 3 then
									%>
								    <option selected value="<%=apIdx%>"><%=apIdx%></option>
									<%
								else
									%>        
								    <option value="<%=apIdx%>"><%=apIdx%></option>
									<%
								end if					
							else
								%>        
								<option value="<%=apIdx%>"><%=apIdx%></option>
								<%
							end if
					end if
			next 
			%></select><label>月</label><%
		'------------------------- 2001/04/26 By Shido.
		else
			
		'--------------- ここまで 2001/04/26 By Shido.
		end if
	end if		
		
	'日セット
	
	'更新時
	if request("hidPhase") = 0 then	
		if cint(aglngDataTotal) > aglngIdx then
			%>
			<select size="1" id="Mankibi_Day" name="selMankibi_Day<%=aglngIdx%>" style="HEIGHT: 22px; WIDTH: 40px"
			onchange="asChkShiharai('selShiharaiMethod<%= aglngIdx%>','selMankibi_Day<%=aglngIdx%>');">
			<%
			for apIdx = 0 to 31 
				if cint(apIdx) = 0 then
					%>
					<option selected value="NOSELECT"></option>	
				    <%
				else
						if apstrDay_Now = "" then
							apDay = 99
						else
							apDay = apstrDay_Now
						end if
						
						if apIdx = cint(apDay) then
							if cint(agstrTblData(0,aglngIdx)) = 3 then
								%>
							    <option selected value="<%=apIdx%>"><%=apIdx%></option>
								<%
							else
								%>        
							    <option value="<%=apIdx%>"><%=apIdx%></option>
								<%
							end if					
						else
							%>        
							<option value="<%=apIdx%>"><%=apIdx%></option>
							<%
						end if
				end if
			next
			%></select><label>日</label></td><div id="divMankibi"></div><%
		'------------------------- 2001/04/26 By Shido.
		else
			
		'--------------- ここまで 2001/04/26 By Shido.
		end if
	end if
		
end sub
%>

<%
Sub KekkaTbl_Disable()
%>
	<body onload="asDispKei(<%=xKingakuKei%>);frmDiscommand.submit();">
	<form name="frmMeisai" target="">
	<input type="hidden" name="hidGoukeiKingaku" >
	<input type="hidden" name="hidSort" value="<%=request("hidSort")%>">
	<input type="hidden" name="hidLastShiharaiCd" value="<%=request("hidLastShiharaiCd")%>">
	
	
	<table WIDTH="560px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = Buying_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = Buying_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = Buying_TABLE_BORDERCOLORLIGHT %>>
		<tr>
			<td noWrap width="60px" height="26px" bgcolor=<% =Buying_TABLE_TITLE %> ALIGN="center"><font color="white">支払方法</font></td>
			<td noWrap width="100px" height="26px" bgcolor=<% = Buying_TABLE_TITLE %> ALIGN="center"><font color="white">支払金額</font></td>
			<td noWrap width="100px" height="26px" bgcolor=<% = Buying_TABLE_TITLE %> ALIGN="center"><font color="white">手形番号</font></td>
			<td noWrap width="300px" height="26px" bgcolor=<% = Buying_TABLE_TITLE %> ALIGN="center"><font color="white">手形満期日</font></td>
		</tr>
<%
		for aglngIdx = 0 to ubound(agstrTblData,2)
%>
			<tr>
				<%
				select case cint(agstrTblData(0,aglngIdx))
					case 0
							agstrTblData(0,aglngIdx) = "振込"
					case 1
							agstrTblData(0,aglngIdx) = "現金"
					case 2
							agstrTblData(0,aglngIdx) = "小切手"
					case 3
							agstrTblData(0,aglngIdx) = "手形"
					case 4
							agstrTblData(0,aglngIdx) = "相殺"
					case 5
							agstrTblData(0,aglngIdx) = "値引"
					case 6
							agstrTblData(0,aglngIdx) = "手数料"
					case else
							agstrTblData(0,aglngIdx) = ""
				end select
				%>
				
				<td noWrap width="60px" height="26px" bgcolor=<% = Buying_TABLE_FIELD %> ALIGN="center"><%=cfSetSpace(agstrTblData(0,aglngIdx))%></td>
				<!--支払金額-->
				<td noWrap width="100px" height="26px" bgcolor=<% = Buying_TABLE_FIELD %> ALIGN="right"><%=cfSetSpace(formatnumber(agstrTblData(1,aglngIdx),0,0,0,-1))%></td>
				<!--手形番号-->
				<td noWrap width="100px" height="26px" bgcolor=<% = Buying_TABLE_FIELD %> ALIGN="right"><%=cfSetSpace(agstrTblData(2,aglngIdx))%></td>
				<!--手形満期日-->
				<td noWrap width="300px" height="26px" bgcolor=<% = Buying_TABLE_FIELD %> ALIGN="left">
				<%
				if (isnull(agstrTblData(3,aglngIdx)) or agstrTblData(3,aglngIdx)="") then 
				%>
					<%=cfSetSpace(agstrTblData(3,aglngIdx))%></td>
				<%
				else
				%>
					<%=cfSetSpace(left(agstrTblData(3,aglngIdx),4) & "年" & mid(agstrTblData(3,aglngIdx),6,2) & "月" & right(agstrTblData(3,aglngIdx),2) & "日")%></td>
				<%
				end if
				%>
			</tr>
<%
		next
%>
	</table>
	
	<p>
	</FORM>
    	<form action="command.asp" method="post" name="frmDiscommand" target="fraCommand">
			<input type="hidden" name="hidphase" value=9>
		</form>
    </body>
<%
end sub
%>





<%
Sub NullHTML()
'************************************************************************
'*  関数名　　: Sub NullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************

	'HTML作成
	%>
	<body>
	
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong>検索データはありませんでした<strong></font>
	</td></tr>
	</table>
	</center>
	
	</body>
	</html>
	<%
end sub
%>

<%
Sub ErrorHTML()
'************************************************************************
'*  関数名　　: Sub ErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　:2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************

	'HTML作成
%>
	<body>

	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong>データベースエラー(管理者に問い合わせてください)<strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
<%
end sub
%>

<% 
Sub asSelsetScript(ByVal apArrayNmHouHou,ByVal apArrayNmY,ByVal apArrayNmM,ByVal apArrayNmD)
'**************************************************************************************
'*	関数名	  :asSelsetScript(ByVal apArrayNmHouHou,ByVal apArrayNmY,ByVal apArrayNmM,ByVal apArrayNmD)
'*  版数　　　: 001
'*  機能概要　: 明細行新規追加時におけるコンボボックス作成
'*  引数　　　: apArrayNmHouHou   支払方法が格納されている配列
'*			  :	apArrayNmY        手形満期日(年)が格納されている配列名(vbscriptで作成したもの)
'*			  :	apArrayNmY		  手形満期日(月)が格納されている配列名(vbscriptで作成したもの)
'*			  :	pArrayNmY		  手形満期日(日)が格納されている配列名(vbscriptで作成したもの)
'*  戻り値　　: 無し
'*  備考　　　:	当ASP読み込み時にvbscriptで作成した配列をこの関数に渡し、その格納ﾃﾞｰﾀを
'*				javascriptの二次元配列にセット。追加ボタン押下時に該当コンボにjavascriptの
'*				二次元配列のデータを渡す。1次元添え字が0のものをコンボのバリュー,1のものを
'*				コンボの表示名称とする。
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'**************************************************************************************

%>	
		<SCRIPT LANGUAGE="JavaScript">
		<!--
		
		//一次元配列宣言
		//支払方法
		apArrayMethod = new Array	
		//手形満期日年
		apArrayYear = new Array			
		//手形満期日月
		apArrayMonth = new Array			
		//手形満期日日
		apArrayDay = new Array			
	
		//二次元配列の定義(支払方法)
		for (idx=0;idx < 7;idx++) {
			apArrayMethod[idx] = new Array
		}
		//二次元配列の定義(手形満期日年)
		for (idx=0;idx < 4;idx++) {
			apArrayYear[idx] = new Array
		}
		//二次元配列の定義(手形満期日月)
		for (idx=0;idx < 12;idx++) {
			apArrayMonth[idx] = new Array
		}
		//二次元配列の定義(手形満期日日)
		for (idx=0;idx < 31;idx++) {
			apArrayDay[idx] = new Array
		}
		
		<%
		Dim idx
		'配列に値をセット(支払方法)
		for idx =0 to 6
		%>
			apArrayMethod[0][<%=idx%>] = "<%=apArrayNmHouHou(0,idx)%>"
			apArrayMethod[1][<%=idx%>] = "<%=apArrayNmHouHou(1,idx)%>"
		<%
		next
		'配列に値をセット(手形満期日年)
		for idx =0 to 3
		%>
			apArrayYear[0][<%=idx%>] = "<%=apArrayNmY(0,idx)%>"
			apArrayYear[1][<%=idx%>] = "<%=apArrayNmY(1,idx)%>"
		<%
		next
		'配列に値をセット(手形満期日月)
		for idx =0 to 12
		%>
			apArrayMonth[0][<%=idx%>] = "<%=apArrayNmM(0,idx)%>"
			apArrayMonth[1][<%=idx%>] = "<%=apArrayNmM(1,idx)%>"
		<%
		next
		'配列に値をセット(手形満期日日)
		for idx =0 to 31
		%>
			apArrayDay[0][<%=idx%>] = "<%=apArrayNmD(0,idx)%>"
			apArrayDay[1][<%=idx%>] = "<%=apArrayNmD(1,idx)%>"
		<%
		next
		%>
		
		//********************************************************************************
		//*	関数名	:	asSetCombo(apControlHouHou,apControlY,apControlM,apControlD,selcd)
		//* 処理概要:   コンボバリュー,名称セット
		//*	引数	:	apControlHouHou,apControlY,apControlM,apControlD  コントロール名
		//*			:   selcd  デフォルト表示行
		//********************************************************************************
		function asSetCombo(apControlHouHou,apControlY,apControlM,apControlD,selcd) {
		    
		    //支払方法未入力の行を検索
			for (var xIdx = 0; xIdx < 7; xIdx++){
				var xName;
				xName = 'selShiharaiMethod' + xIdx;
				if (document.frmMeisai.elements[xName].selectedIndex == -1){ 
					break;
				}
			}	
		    //更新フラグを新規にする
		    document.frmMeisai.elements['hidKoushinFlg'+ xIdx].value = 1
		    
		    //追加ボタンが押下されたら支払金額に0を挿入
		    document.frmMeisai.elements['txtKingaku' + xIdx].value = 0;
		    
		    //明細行が6行になったら追加ボタン押下不可に
		    if (xIdx==6){
				document.frmMeisai.btnTuika.disabled = true;
		    }
		    
		    //支払方法
		    //検索部支払方法と一致するデータをselectedにする
		    document.frmMeisai.elements[apControlHouHou + xIdx].length = 7
		    for (var i=0; i<=6 ; i++){
				document.frmMeisai.elements[apControlHouHou + xIdx][i].value = apArrayMethod[0][i];
				document.frmMeisai.elements[apControlHouHou + xIdx][i].text = apArrayMethod[1][i];
				if (parent.fraKensaku.document.frmSearch.hidShiharaiHouhou.value == apArrayMethod[0][i]){
					document.frmMeisai.elements[apControlHouHou + xIdx][i].selected = true;
					}
		    }
		    //手形満期日(年)
		    document.frmMeisai.elements[apControlY + xIdx].length = 4
		    for (var i=0; i<=3 ; i++){
				document.frmMeisai.elements[apControlY + xIdx][i].value = apArrayYear[0][i];
				document.frmMeisai.elements[apControlY + xIdx][i].text = apArrayYear[1][i];
				if (selcd == apArrayYear[0][i]){
					document.frmMeisai.elements[apControlY + xIdx].selected = true;
					}
		    }
		    //手形満期日(月)
		    document.frmMeisai.elements[apControlM + xIdx].length = 13
		    for (var i=0; i<=12 ; i++){
				document.frmMeisai.elements[apControlM + xIdx][i].value = apArrayMonth[0][i];
				document.frmMeisai.elements[apControlM + xIdx][i].text = apArrayMonth[1][i];
				if (selcd == apArrayMonth[0][i]){
					document.frmMeisai.elements[apControlM + xIdx].selected = true;
					}
		    }
		    //手形満期日(日)
		    document.frmMeisai.elements[apControlD + xIdx].length = 32
		    for (var i=0; i<=31 ; i++){
				document.frmMeisai.elements[apControlD + xIdx][i].value = apArrayDay[0][i];
				document.frmMeisai.elements[apControlD + xIdx][i].text = apArrayDay[1][i];
				if (selcd == apArrayDay[0][i]){
					document.frmMeisai.elements[apControlD + xIdx].selected = true;
					}
		    }
	}

		-->
		</SCRIPT>

<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errMsg=<% = agstrErrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>

<%
End Sub
%>
<%
Sub asDatanone_HTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: データなしHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/21 Ver 001 版数を001とする  by 山本
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoDataNone()
	{
		top.location.href = "Data_none.asp?errMsg=<% = agstrErrMsg %>" 
	}
	-->
	</script>
	<body OnLoad="GotoDataNone();"></body>

<%
End Sub
%>

<% 
Sub asShinkiTuikaJscript()
'**************************************************************************************
'*	関数名      : Sub asShinkiTuikaJscript()
'*  機能概要    : 新規登録時の明細追加ボタン押下処理
'*  引数        : 無し
'*  更新履歴    : 2001/04/26 Ver 001 版数を001とする  by 志藤
'*              : Rev 21.12.2  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No23 by 吉村
'**************************************************************************************

%>	
<SCRIPT LANGUAGE="JavaScript">
<!--
var xGyo=<%=agintMeisaiCnt%>;	//行カウント

function GyoTuika(){
var xStr="";
var i;

	if (xGyo > 6){
		alert("これ以上追加できません");
		return false;
	}
	//更新フラグを新規にする 
	document.frmMeisai.elements['hidKoushinFlg'+ xGyo].value = 1
	//支払方法
	xStr = '<select name="selShiharaiMethod' + xGyo + '" style="HEIGHT: 22px; WIDTH:100%">'
	if (parent.fraKensaku.document.frmSearch.hidShiharaiHouhou.value == 0){
		xStr = xStr + '<option value="0" selected>振込</option>'
	}else{
		xStr = xStr + '<option value="0">振込</option>'}
	if (parent.fraKensaku.document.frmSearch.hidShiharaiHouhou.value == 1){
		xStr = xStr + '<option value="1" selected>現金</option>'
	}else{
		xStr = xStr + '<option value="1">現金</option>'}
	if (parent.fraKensaku.document.frmSearch.hidShiharaiHouhou.value == 2){
		xStr = xStr + '<option value="2" selected>小切手</option>'
	}else{
		xStr = xStr + '<option value="2">小切手</option>'}
	if (parent.fraKensaku.document.frmSearch.hidShiharaiHouhou.value == 3){
		xStr = xStr + '<option value="3" selected>手形</option>'
	}else{
		xStr = xStr + '<option value="3">手形</option>'}
	if (parent.fraKensaku.document.frmSearch.hidShiharaiHouhou.value == 4){
		xStr = xStr + '<option value="4" selected>相殺</option>'
	}else{
		xStr = xStr + '<option value="4">相殺</option>'}
	if (parent.fraKensaku.document.frmSearch.hidShiharaiHouhou.value == 5){
		xStr = xStr + '<option value="5" selected>値引</option>'
	}else{
		xStr = xStr + '<option value="5">値引</option>'}
	if (parent.fraKensaku.document.frmSearch.hidShiharaiHouhou.value == 6){
		xStr = xStr + '<option value="6" selected>手数料</option></select>'
	}else{
		xStr = xStr + '<option value="6">手数料</option></select>'}
	divHouhou[xGyo].innerHTML = xStr;
	//支払い金額
	xStr = '<input type="text"'
	xStr = xStr + ' style="text-align:right;width:100%"'
	xStr = xStr + ' name="txtKingaku' + xGyo + '"'
	xStr = xStr + ' maxlength="11"'
	xStr = xStr + ' value="0"'
	xStr = xStr + ' data-initial="0"'
	xStr = xStr + ' onfocus="txtKingaku' + xGyo + '.focus();"'
	xStr = xStr + ' onblur="afOnBlurTxtKingaku(this, ' + xGyo + ')">'
	divKingaku[xGyo].innerHTML = xStr;
	//手形番号
	xStr = '<input type="text"'
	xStr = xStr + ' style="text-align:right;width:100%"'
	xStr = xStr + ' name=txtTegataNo' + xGyo + ''
	xStr = xStr + ' maxlength="8"'
	xStr = xStr + ' value=""'
	xStr = xStr + ' data-initial=""'
	xStr = xStr + ' onkeyup=asChkShiharai("selShiharaiMethod' + xGyo + '","txtTegataNo' + xGyo + '");'
	xStr = xStr + ' onfocus="txtTegataNo' + xGyo + '.focus();"'
	xStr = xStr + ' onblur="afOnBlurTxtTegataNo(this, ' + xGyo + ')">'
	divBango[xGyo].innerHTML = xStr;					 
	//手形満期日			  
	xStr = '<select size="1" id="Mankibi_Year" name="selMankibi_Year' + xGyo + '" style="HEIGHT: 22px; WIDTH: 60px" '
	xStr = xStr + 'onchange=asChkShiharai("selShiharaiMethod' + xGyo + '","selMankibi_Year' + xGyo + '");>'
	xStr = xStr + '<option selected value="NOSELECT"></option>'
	for (i=<% =datepart("yyyy",now)-1 %>; i<=<% =datepart("yyyy",now)+1 %>; i++){
	xStr = xStr + '<option value="' + i + '" name="ShiharaiY(' + i + ')">' + i + '</option>'
	}
	xStr = xStr + '</select><label>年 </label>'
	xStr = xStr + '<select size="1" id="Mankibi_Month" name="selMankibi_Month' + xGyo + '" style="HEIGHT: 22px; WIDTH: 40px" '
	xStr = xStr + 'onchange=asChkShiharai("selShiharaiMethod' + xGyo + '","selMankibi_Month' + xGyo + '");>'
	xStr = xStr + '<option selected value="NOSELECT"></option>'
	for (i=1; i<13; i++){
	xStr = xStr + '<option value="' + i + '">' + i + '</option>'
	}
	xStr = xStr + '</select><label>月 </label>'	
	xStr = xStr + '<select size="1" id="Mankibi_Day" name="selMankibi_Day' + xGyo + '" style="HEIGHT: 22px; WIDTH: 40px" '
	xStr = xStr + 'onchange=asChkShiharai("selShiharaiMethod' + xGyo + '","selMankibi_Day' + xGyo + '");>'
	xStr = xStr + '<option selected value="NOSELECT"></option>'
	for (i=1; i<32; i++){
	xStr = xStr + '<option value="' + i + '">' + i + '</option>'
	}
	xStr = xStr + '</select><label>日 </label>' 
	divMankibi[xGyo].innerHTML = xStr;

	xGyo = xGyo + 1;
	if (xGyo > 6){
		document.frmMeisai.btnTuika.disabled = true;
	}
}
//-->
</SCRIPT>
<%
end sub
%>