<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : update.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 登録画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2006/12/27 Ver 001 版数を001とする  by 山村
'*                : 2012/10/11 Rev 12.10.1 掲示板ﾒｰﾙ送信対応 by 井上
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

-->
</script>
</head>

<%
Const MODE_DISP = "0"	'詳細表示モード時
Const MODE_ADD = "1"	'登録モード時
Const MODE_UPD = "2"	'更新モード時
Const MODE_DEL = "3"	'削除モード時
Const COL_MAIL=0		'ﾒｰﾙｱﾄﾞﾚｽ
Const COL_SOUSIN=1		'送信区分
Const COL_EIGYO=2		'営業所名称
Const COL_KIGYO=3		'企業名称
Const COL_TENPO=4		'店舗名称
Const COL_TIME=5		'送信時刻
Const COL_SETTEI=6		'送信設定
Const COL_EIGYOCD=7		'営業所CD
Const COL_KIGYOCD=8		'企業CD
Const COL_TENPOCD=9		'店舗CD

Const CON_DEBUG="Debug"
'Const CON_DEBUG=""

Dim apintPhase				'更新フェイズ（else:登録表示,0:更新表示,1:登録,2:更新）
Dim apintSoushinSettei		''ﾒｰﾙ送信設定(0:受注のみ,1:掲示板のみ,2:両方)
Dim aplngShiiresakiCd		'仕入先コード	
Dim aplngEigyoCd			'営業所コード
Dim aplngKigyoCd			'企業コード
Dim aplngTenpoCd			'店舗コード
Dim apintSoushinKbn			'ﾒｰﾙ送信区分(0:常時,1:データ有時)
Dim apstrEigyosyoM()		'M_仕入先営業所データ
Dim apintEigyosyoCnt		'営業所件数
Dim apstrKigyoM()			'M_企業データ
Dim apintKigyoCnt			'企業件数
Dim apKigyoResult			'企業検索結果
Dim apstrTenpoM()			'M_店舗データ
Dim apintTenpoCnt			'店舗件数
Dim apTenpoResult			'店舗検索結果
Dim apSoushinTime			'送信時刻
Dim apstrData()				'登録ﾃﾞｰﾀ格納配列
Dim apintCnt				'ﾃﾞｰﾀ件数
	
	'メイン
	call Main

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "Main(mailupdate.asp):処理開始", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

	'ﾃﾞｰﾀﾍﾞｰｽ接続
	if Not(cfConnectDatabase) then
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "Main(mailupdate.asp):ﾃﾞｰﾀﾍﾞｰｽ接続失敗", "Error","gmf110")
		call asDisplayMsg(99)
		exit sub
	end if

	'引継情報を変数に格納
	apintPhase			= Request("hidPhase")
	aplngShiiresakiCd	= Request("hidShiiresaki")			
	aplngEigyoCd = Request("selEigyo")			
	if aplngEigyoCd="" then
		aplngEigyoCd="9999"
	end if
	aplngTenpoCd = Request("selTenpo")
	if aplngTenpoCd="" then
		aplngTenpoCd="0"
	end if
	aplngKigyoCd = Request("selKigyo")
	apintSoushinKbn = Request("radSoushinKbn")
	apSoushinTime = Request("selSouhinH") & ":" & Request("selSouhinM")
	if apSoushinTime=":" then
		apSoushinTime=""
	end if
	apintSoushinSettei = Request("radSoushinSettei")

	'Listbox用のデータを取得(登録時のみ）
	select case cstr(apintPhase)
	case MODE_DISP
		'ﾃﾞｰﾀ取得
		if Not(afGetData) then exit sub
		call asUpdEditHTML
	case MODE_ADD
		if Not(afAddData) then exit sub
	case MODE_UPD
		if Not(afUpdData) then exit sub
	case MODE_DEL
		if Not(afDelData) then exit sub
	case else
		'ﾃﾞｰﾀ取得
		if Not(afGetMst) then exit sub
		call asAddEditHTML
	end select

end sub
%>



<%
Function afGetMst()
'************************************************************************
'*  関数名　　: afGetMst() 
'*  版数　　　: 001
'*  機能概要　: ﾏｽﾀﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 正常: true, 失敗: false
'*  備考　　　:
'*  更新履歴　: 2006/12/26 Rev 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xResult

	afGetMst = false

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "afGetMst(mailupdate.asp):ﾃﾞｰﾀ取得", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

	'営業所ﾏｽﾀ検索
	xSql = "SELECT 9999,'全営業所' FROM M_仕入先 WHERE 仕入先CD = " & aplngShiiresakiCd 
	xSql = xSql & " UNION SELECT 0,'営業所未設定' FROM M_仕入先 WHERE 仕入先CD = " & aplngShiiresakiCd 
	xSql = xSql & " UNION SELECT convert(money,営業所CD),営業所名称 "
	xSql = xSql & " FROM M_仕入先営業所"
	xSql = xSql & " WHERE 仕入先CD = " & aplngShiiresakiCd
	xSql = xSql & " ORDER BY 1"

	xResult = cfMkArraySearchData(xSql, apintEigyosyoCnt, apstrEigyosyoM, false)

	Select Case xResult
	Case SQL_DATA_NONE	'ﾃﾞｰﾀなし(仕入先もない)
		Call asDisplayMsg(1)
		Exit Function
	Case SQL_NG		' SQLエラー発生
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afGetMst(mailupdate.asp):ﾃﾞｰﾀ(営業所)取得[" & ERR.DESCRIPTION & "]", "Error","gmf110")
		Call asDisplayMsg(99)
		Exit Function
	End Select

	'企業ﾏｽﾀ検索
	xSql = "SELECT 0,'全企業' FROM M_仕入先 WHERE 仕入先CD = " & aplngShiiresakiCd 
	xSql = xSql & " UNION SELECT M_企業選択.企業CD,企業略称"
	xSql = xSql & " FROM"
	xSql = xSql & " (SELECT * FROM M_企業選択 WHERE 仕入先CD = " & aplngShiiresakiCd & ") M_企業選択"
	xSql = xSql & " INNER JOIN M_企業"
	xSql = xSql & " ON M_企業選択.企業CD=M_企業.企業CD"
	xSql = xSql & " ORDER BY 1"

	apKigyoResult = cfMkArraySearchData(xSql, apintKigyoCnt, apstrKigyoM, false)

	Select Case apKigyoResult
	Case SQL_DATA_NONE	'ﾃﾞｰﾀなし(仕入先もない)
		Call asDisplayMsg(1)
		Exit Function
	Case SQL_NG			'SQLエラー発生
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afGetMst(mailupdate.asp):ﾃﾞｰﾀ(企業)取得[" & ERR.DESCRIPTION & "]", "Error","gmf110")
		Call asDisplayMsg(99)
		Exit Function
	End Select

	'店舗ﾏｽﾀ検索
	xSql = "SELECT M_企業選択.企業CD,M_店舗仕入先選択.店舗CD,店舗名称"
	xSql = xSql & " FROM"
	xSql = xSql & " (SELECT * FROM M_企業選択 WHERE 仕入先CD = " & aplngShiiresakiCd & ") M_企業選択"
	xSql = xSql & " INNER JOIN M_店舗"
	xSql = xSql & " ON M_企業選択.企業CD=M_店舗.企業CD"
	xSql = xSql & " INNER JOIN M_店舗仕入先選択"
	xSql = xSql & " ON M_店舗.企業CD=M_店舗仕入先選択.企業CD"
	xSql = xSql & " AND M_店舗.店舗CD=M_店舗仕入先選択.店舗CD"
	xSql = xSql & " AND M_企業選択.仕入先CD=M_店舗仕入先選択.仕入先CD"
	xSql = xSql & " ORDER BY 1,2"

	apTenpoResult = cfMkArraySearchData(xSql, apintTenpoCnt, apstrTenpoM, false)

	Select Case apTenpoResult
	Case SQL_NG			'SQLエラー発生
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afGetMst(mailupdate.asp):ﾃﾞｰﾀ(店舗)取得[" & ERR.DESCRIPTION & "]", "Error","gmf110")
		Call asDisplayMsg(99)
		Exit Function
	End Select

	'親子リスト配列作成
	cgstrSecondValueNm = "valTenpo"		'店舗リストボックスVALUE JavaScript格納配列名
	cgstrSecondTextNm  = "txtTenpo"		'店舗リストボックスTEXT JavaScript格納配列名
	cgstrSecondCountNm = "cntTenpo"		'店舗リスト組織上位毎カウント JavaScript格納配列


	' 企業データ(親側)データをセット
	Call csMoveArray(apstrKigyoM, cgintFirst)
	' 配送パターンデータ(子側)データをセット
	Call csMoveArray(apstrTenpoM, cgintSecond)
	' 親子関係を作成
	Call csMakeSecondArray(apTenpoResult, apintKigyoCnt,0,0,1,2)
	Call csChgSecondListValue

	afGetMst = true
	
End Function
%>

<%
function afGetData()
'************************************************************************
'*  関数名　　: afGetData() 
'*  版数　　　: 001
'*  機能概要　: ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/12/27 Ver 001 版数を001とする  by 山村
'*            : 2012/10/11 Rev 12.10.1 業務区分の条件を削除、データ無しのときの処理追加 by 井上
'************************************************************************
Dim xSql
Dim xResult
	
	afGetData=false

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "afGetData(mailupdate.asp):ﾃﾞｰﾀ取得", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

	xSql = "SELECT"
	xSql = xSql & " TBL_ﾒｲﾝ.ﾒｰﾙｱﾄﾞﾚｽ"
	xSql = xSql & ",TBL_ﾒｲﾝ.送信区分"
	xSql = xSql & ",CASE WHEN TBL_ﾒｲﾝ.営業所CD=9999 THEN '全営業所' ELSE IsNull(M_仕入先営業所.営業所名称,'') END"
	xSql = xSql & ",IsNull(M_企業.企業略称,'')"
	xSql = xSql & ",IsNull(M_店舗.店舗名称,'')"
	xSql = xSql & ",TBL_ﾒｲﾝ.送信時刻"
	xSql = xSql & ",TBL_ﾒｲﾝ.業務区分"
	xSql = xSql & ",TBL_ﾒｲﾝ.営業所CD"
	xSql = xSql & ",TBL_ﾒｲﾝ.企業CD"
	xSql = xSql & ",TBL_ﾒｲﾝ.店舗CD"
	'FROM
	xSql = xSql & " FROM (SELECT * FROM M_送信ﾒｰﾙ管理"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql &	" AND 店舗CD=" & aplngTenpoCd
	xSql = xSql &	" AND 仕入先CD=" & aplngShiiresakiCd
	xSql = xSql &	" AND 営業所CD=" & aplngEigyoCd
	xSql = xSql &	" AND ﾒｰﾙｱﾄﾞﾚｽ='" & Request("txtMail") & "'"
	xSql = xSql & ") TBL_ﾒｲﾝ"
	'JOIN
	xSql = xSql & " LEFT JOIN M_仕入先営業所"
	xSql = xSql &   " ON TBL_ﾒｲﾝ.仕入先CD=M_仕入先営業所.仕入先CD"
	xSql = xSql &  " AND CONVERT(MONEY,TBL_ﾒｲﾝ.営業所CD)=CONVERT(MONEY,M_仕入先営業所.営業所CD)"
	'JOIN
	xSql = xSql & " LEFT JOIN M_企業"
	xSql = xSql &   " ON TBL_ﾒｲﾝ.企業CD=M_企業.企業CD"
	'JOIN
	xSql = xSql & " LEFT JOIN M_店舗"
	xSql = xSql &   " ON TBL_ﾒｲﾝ.企業CD=M_店舗.企業CD"
	xSql = xSql &  " AND TBL_ﾒｲﾝ.店舗CD=M_店舗.店舗CD"
	'ORDER
	xSql = xSql & " ORDER BY TBL_ﾒｲﾝ.ﾒｰﾙｱﾄﾞﾚｽ,TBL_ﾒｲﾝ.営業所CD,TBL_ﾒｲﾝ.企業CD,TBL_ﾒｲﾝ.店舗CD"
		
	xResult = cfMkArraySearchData(xSql, apintCnt, apstrData, false)

	Select Case xResult
	Case SQL_DATA_NONE	'ﾃﾞｰﾀなし
		Call asDisplayMsg(3)
		Exit Function
	Case SQL_NG			'SQLエラー発生
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(err.number, "afGetData(mailupdate.asp):ﾃﾞｰﾀ(送信ﾒｰﾙ管理)取得[" & ERR.DESCRIPTION & "]", "Error","gmf110")
		Call asDisplayMsg(99)
		Exit Function
	End Select

	afGetData=true
	
End Function
%>

<%
Sub asAddEditHTML()
'************************************************************************
'*  関数名　　: asAddEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規時HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/12/27 Ver 001 版数を001とする  by 山村
'*            : 2012/10/11 Rev 12.10.1 送信設定を追加 by 井上
'************************************************************************
Dim xRow

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asAddEditHTML(mailupdate.asp):HTML作成", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

'HTML作成
%>
<script Language="JavaScript">
<!--
function ajChangeKigyo(){
	if (frmUpdate.radJoken[1].checked){
		csChgSecondListValue(frmUpdate.selTenpo,frmUpdate.selKigyo.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo);
	}
}

function ajCtlControl(){
	if (frmUpdate.radJoken[1].checked){
		frmUpdate.selEigyo.selectedIndex=0;
		frmUpdate.selEigyo.disabled=true;
		frmUpdate.selTenpo.disabled=false;
	}else{
		frmUpdate.selEigyo.disabled=false;
		frmUpdate.selTenpo.selectedIndex=0;
		frmUpdate.selTenpo.disabled=true;
	}
}	

function ajAddData(){
	if (csFuncIsBlank(frmUpdate.txtMail,"ﾒｰﾙｱﾄﾞﾚｽ")==false){return}
	if (csFuncChkZenkaku(frmUpdate.txtMail)==false){return}
	if (csFuncChkLength(frmUpdate.txtMail,50)==false){return}
	if (csMailAddChk(frmUpdate.txtMail,"ﾒｰﾙｱﾄﾞﾚｽ")==false){return}
	if (frmUpdate.selSouhinH.value!="" || frmUpdate.selSouhinM.value!=""){
		if (frmUpdate.selSouhinH.value+":"+frmUpdate.selSouhinM.value=="05:30"){
			alert("送信時刻は05:30以外を設定して下さい");
			return false;
		}
		if ((frmUpdate.selSouhinH.value!="" && frmUpdate.selSouhinM.value=="") || (frmUpdate.selSouhinH.value=="" && frmUpdate.selSouhinM.value!="")){
			alert("送信時刻の設定が誤っています");
			return false;
		}
	}
	if (confirm("登録しますか？")){
		frmUpdate.submit();
	}else{
		return false;
	}
}
<%
	call csMailAddChk 
	call csFuncIsBlank
	call csFuncChkZenkaku
	call csFuncChkLength
%>


//-->
</script>

<body onload="ajCtlControl();csChgSecondListValue(frmUpdate.selTenpo,frmUpdate.selKigyo.selectedIndex,null,false,false,valTenpo,txtTenpo,cntTenpo);">

	<form action="mailupdate.asp" method="post" name="frmUpdate" target="_self" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="<%=MODE_ADD%>">									
	<input type="hidden" name="hidShiiresaki" value="<%=Request("hidShiiresaki")%>">

	<table Align="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="25px">
		<td width="80px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">選択条件</font></td>
		<td width="230px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="radio" name="radJoken" value="0" checked onclick="ajCtlControl();">営業所
			<input type="radio" name="radJoken" value="1" onclick="ajCtlControl();">店舗</td>
		<td width="80px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">営業所名</font></td>
		<td width="200px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select size="1" style="width:100%" name="selEigyo">
<%
	call csMakeList(apstrEigyosyoM,0,1,null,false,apintEigyosyoCnt)
%>	
			</select></td>
		<td width="80px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td width="230px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="text" name="txtMail" style="width:100%" maxlength="80px"></td></tr>
	<tr height="25px">
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">送信区分</font></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="radio" name="radSoushinKbn" value="0" checked>常時
			<input type="radio" name="radSoushinKbn" value="1">受注有時</td>
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">企業名</font></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select size="1" style="width:100%" name="selKigyo" onchange="ajChangeKigyo();">
<%
	call csMakeList(apstrKigyoM,0,1,null,false,apintKigyoCnt)
%>	
			</select></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">送信時刻</font></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select size="1" style="width:40px;" name="selSouhinH">
				<option value=""></option>
<%
	for xRow=0 to 23 
		if xRow<>6 then
			Response.Write "<option value=" & cfZeroFmt(xRow,2) & ">" & cfZeroFmt(xRow,2) & "</option>"
		end if
	next
%>
			</select>：
			<select size="1" style="width:40px" name="selSouhinM">
				<option value=""></option>
				<option value="00">00</option>
				<option value="30">30</option>
			</select>
			<label>※受注のみ反映</label>
			</td></tr>
	<tr height="25px">
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">送信設定</font></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="radio" name="radSoushinSettei" value="0" checked>受注のみ
			<input type="radio" name="radSoushinSettei" value="1">掲示板のみ
			<input type="radio" name="radSoushinSettei" value="2">両方</td>
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">店舗名</font></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select size="1" style="width:100%" name="selTenpo"></select></td>
		<td align="center" colspan="2" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="button" value="登録" style="WIDTH: 50px" onclick="ajAddData();" id="btnUpd" name="btnUpd">
		</td></tr>

	</table>

	</form>
	</center>
</body>
</html>
<%
end sub
%>

<%
Sub asUpdEditHTML()
'************************************************************************
'*  関数名　　: asUpdEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 更新時HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/12/27 Ver 001 版数を001とする  by 山村
'*            : 2012/10/11 Rev 12.10.1 送信設定の追加 by 井上
'************************************************************************
Dim xJoken
Dim xSoshin(1)
Dim xSettei(2)
Dim xSelected
Dim xRow

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "asUpdEditHTML(mailupdate.asp):HTML作成", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

	if apstrData(COL_TENPOCD,0)="0" then
		xJoken="営業所"
	else
		xJoken="店舗"
	end if
	
	if apstrData(COL_SOUSIN,0)="0" then
		xSoshin(0)="checked"
		xSoshin(1)=""
	else
		xSoshin(0)=""
		xSoshin(1)="checked"
	end if
	
	Select Case apstrData(COL_SETTEI,0)
	Case "0"
		xSettei(0)="checked"
		xSettei(1)=""
		xSettei(2)=""
	Case "1"
		xSettei(0)=""
		xSettei(1)="checked"
		xSettei(2)=""
	Case else
		xSettei(0)=""
		xSettei(1)=""
		xSettei(2)="checked"
	End Select
%>
<script Language="JavaScript">
<!--
function ajUpdData(){
	if (frmUpdate.selSouhinH.value!="" || frmUpdate.selSouhinM.value!=""){
		if (frmUpdate.selSouhinH.value+":"+frmUpdate.selSouhinM.value=="05:30"){
			alert("送信時刻は05:30以外を設定して下さい");
			return false;
		}
		if ((frmUpdate.selSouhinH.value!="" && frmUpdate.selSouhinM.value=="") || (frmUpdate.selSouhinH.value=="" && frmUpdate.selSouhinM.value!="")){
			alert("送信時刻の設定が誤っています");
			return false;
		}
	}
	if (confirm("更新しますか？")){
		frmUpdate.hidPhase.value=<%=MODE_UPD%>;
		frmUpdate.submit();
	}else{
		return false;
	}
}
function ajDelData(){
	if (confirm("削除しますか？")){
		frmUpdate.hidPhase.value=<%=MODE_DEL%>;
		frmUpdate.submit();
	}else{
		return false;
	}
}
//-->
</script>
<body>

	<form action="mailupdate.asp" method="post" name="frmUpdate" target="_self" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="<%=MODE_UPD%>">									
	<input type="hidden" name="hidShiiresaki" value="<%=Request("hidShiiresaki")%>">

	<table Align="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="25px">
		<td width="80px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">選択条件</font></td>
		<td width="230px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>&nbsp;<%=xJoken%></td>
		<td width="80px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">営業所名</font></td>
		<td width="200px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="hidden" name="selEigyo" value="<%=apstrData(COL_EIGYOCD,0)%>">
			&nbsp;<%=apstrData(COL_EIGYO,0)%></td>
		<td width="80px" align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">ﾒｰﾙｱﾄﾞﾚｽ</font></td>
		<td width="230px" align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="hidden" name="txtMail" value="<%=apstrData(COL_MAIL,0)%>">
			&nbsp;<%=apstrData(COL_MAIL,0)%></td></tr>
	<tr height="25px">
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">送信区分</font></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="radio" name="radSoushinKbn" value="0" <%=xSoshin(0)%>>常時
			<input type="radio" name="radSoushinKbn" value="1" <%=xSoshin(1)%>>受注有時</td>
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">企業名</font></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="hidden" name="selKigyo" value="<%=apstrData(COL_KIGYOCD,0)%>">
			&nbsp;<%=apstrData(COL_KIGYO,0)%></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">送信時刻</font></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<select size="1" style="width:40px" name="selSouhinH">
				<option value=""></option>
<%
	for xRow=0 to 23 
		xSelected=""
		if cfZeroFmt(xRow,2)= LEFT(apstrData(COL_TIME,0),2) then
			xSelected="selected"
		end if
		if xRow<>6 then
			Response.Write "<option value=" & cfZeroFmt(xRow,2) & " " & xSelected & ">" & cfZeroFmt(xRow,2) & "</option>"
		end if
	next
%>
			</select>：
			<select size="1" style="width:40px" name="selSouhinM">
				<option value=""></option>
<%
	for xRow=0 to 30 step 30 
		xSelected=""
		if cfZeroFmt(xRow,2)= RIGHT(apstrData(COL_TIME,0),2) then
			xSelected="selected"
		end if
		Response.Write "<option value=" & cfZeroFmt(xRow,2) & " " & xSelected & ">" & cfZeroFmt(xRow,2) & "</option>"
	next
%>
			</select>
			<label>※受注のみ反映</label>
			</td></tr>
	<tr height="25px">
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">送信設定</font></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="radio" name="radSoushinSettei" value="0" <%=xSettei(0)%>>受注のみ
			<input type="radio" name="radSoushinSettei" value="1" <%=xSettei(1)%>>掲示板のみ
			<input type="radio" name="radSoushinSettei" value="2" <%=xSettei(2)%>>両方</td>
		<td align="left" bgcolor=<% = MASTER_TABLE_TITLE %>><font color="white">店舗名</font></td>
		<td align="left" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="hidden" name="selTenpo" value="<%=apstrData(COL_TENPOCD,0)%>">
			&nbsp;<%=apstrData(COL_TENPO,0)%></td>
		<td align="center" colspan="2" bgcolor=<% = MASTER_TABLE_FIELD %>>
			<input type="button" value="更新" style="WIDTH: 50px" onclick="ajUpdData();" id="btnUpd" name="btnUpd">&nbsp;&nbsp;
			<input type="button" value="削除" style="WIDTH: 50px" onclick="ajDelData();" id="btnDel" name="btnDel">
		</td></tr>

	</table>

	</form>
	</center>
</body>
</html>

<%
end sub
%>

<%
function afAddData()
'************************************************************************
'*  関数名　　: afAddData() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/12/27 Ver 001 版数を001とする  by 山村
'*            : 2012/10/11 Rev 12.10.1 業務区分の条件を削除、登録時の業務区分の設定値修正 by 井上
'************************************************************************
Dim xSql
Dim xErrNo
Dim xErrMsg

On error resume next

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "afAddData(mailupdate.asp):ﾃﾞｰﾀ登録", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

	afAddData=false
	
	xSql = "SELECT * FROM M_送信ﾒｰﾙ管理"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql &	" AND 店舗CD=" & aplngTenpoCd
	xSql = xSql &	" AND 仕入先CD=" & aplngShiiresakiCd
	xSql = xSql &	" AND 営業所CD=" & aplngEigyoCd
	xSql = xSql &	" AND ﾒｰﾙｱﾄﾞﾚｽ='" & Request("txtMail") & "'"
	
	objRS.Open xSql,objConn,3
	
	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(xErrNo, "afAddData(mailupdate.asp):ﾃﾞｰﾀ登録[" & xErrMsg & "]", "Error","gmf110")
		call asDisplayMsg(99)
		exit function
	end if
	
	if Not(objRS.eof) then
		call asDisplayMsg(2)
		objRS.close
		exit function
	end if
	
	objRS.close
	
	xSql = "INSERT INTO M_送信ﾒｰﾙ管理"
	xSql = xSql & " (業務区分,企業CD,店舗CD,仕入先CD,営業所CD,送信区分,ﾒｰﾙｱﾄﾞﾚｽ,送信時刻,前回起動日時,ﾕｰｻﾞID,更新日付)"
	xSql = xSql & " VALUES"
	xSql = xSql & " ("
	xSql = xSql & apintSoushinSettei				'業務区分
	xSql = xSql & "," & aplngKigyoCd				'企業CD
	xSql = xSql & "," & aplngTenpoCd				'店舗CD
	xSql = xSql & "," & aplngShiiresakiCd			'仕入先CD
	xSql = xSql & "," & aplngEigyoCd				'営業所CD
	xSql = xSql & "," & apintSoushinKbn				'送信区分
	xSql = xSql & ",'" & Request("txtMail") & "'"	'ﾒｰﾙｱﾄﾞﾚｽ
	xSql = xSql & ",'" & apSoushinTime & "'"		'送信時刻
	xSql = xSql & ",''"								'前回起動日時
	xSql = xSql & ",'" & Session("LogonID") & "'"
	xSql = xSql & ",'" & cfSetDatetime() & "'"
	xSql = xSql & ")"
	
	objConn.execute xSql
	
	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(xErrNo, "afAddData(mailupdate.asp):ﾃﾞｰﾀ登録[" & xErrMsg & "]", "Error","gmf110")
		CALL csInsLog(1,xSql,0,xErrNo,xErrMsg,FALSE)
		call asDisplayMsg(99)
		exit function
	else
		CALL csInsLog(1,xSql,apintRecCont,xErrNo,xErrMsg,FALSE)
	end if
	
	afAddData=true

'HTML作成
%>
<body onload="parent.fraCommand.frmIchiran.submit();parent.fraCommand.frmShinki.submit();">	
</body>
</html>
<%	
end function
%>

<%
function afUpdData()
'************************************************************************
'*  関数名　　: afUpdData() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/12/27 Ver 001 版数を001とする  by 山村
'*            : 2012/10/11 Rev 12.10.1 業務区分の条件を削除、業務区分を更新項目に追加 by 井上
'************************************************************************
Dim xSql
Dim xErrNo
Dim xErrMsg

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "afUpdData(mailupdate.asp):ﾃﾞｰﾀ更新", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

On error resume next

	afUpdData=false
	
	xSql = "SELECT * FROM M_送信ﾒｰﾙ管理"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql &	" AND 店舗CD=" & aplngTenpoCd
	xSql = xSql &	" AND 仕入先CD=" & aplngShiiresakiCd
	xSql = xSql &	" AND 営業所CD=" & aplngEigyoCd
	xSql = xSql &	" AND ﾒｰﾙｱﾄﾞﾚｽ='" & Request("txtMail") & "'"
	
	objRS.Open xSql,objConn,3
	
	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(xErrNo, "afUpdData(mailupdate.asp):ﾃﾞｰﾀ更新[" & xErrMsg & "]", "Error","gmf110")
		call asDisplayMsg(99)
		exit function
	end if
	
	if objRS.eof then
		call asDisplayMsg(3)
		objRS.close
		exit function
	end if
	
	objRS.close
	
	xSql = "UPDATE M_送信ﾒｰﾙ管理 SET"
	xSql = xSql & " 業務区分=" & apintSoushinSettei
	xSql = xSql & ",送信区分=" & apintSoushinKbn
	xSql = xSql & ",送信時刻='" & apSoushinTime & "'"
	xSql = xSql & ",ﾕｰｻﾞID='" & Session("LogonID") & "'"
	xSql = xSql & ",更新日付='" & cfSetDatetime() & "'"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql &	" AND 店舗CD=" & aplngTenpoCd
	xSql = xSql &	" AND 仕入先CD=" & aplngShiiresakiCd
	xSql = xSql &	" AND 営業所CD=" & aplngEigyoCd
	xSql = xSql &	" AND ﾒｰﾙｱﾄﾞﾚｽ='" & Request("txtMail") & "'"
	
	objConn.execute xSql
	
	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(xErrNo, "afUpdData(mailupdate.asp):ﾃﾞｰﾀ更新[" & xErrMsg & "]", "Error","gmf110")
		CALL csInsLog(1,xSql,0,xErrNo,xErrMsg,FALSE)
		call asDisplayMsg(99)
		exit function
	else
		CALL csInsLog(1,xSql,apintRecCont,xErrNo,xErrMsg,FALSE)
	end if
	
	afUpdData=true

'HTML作成
%>
<body onload="parent.fraCommand.frmIchiran.submit();parent.fraCommand.frmShinki.submit();">	
</body>
</html>
<%	
end function
%>


<%
function afDelData()
'************************************************************************
'*  関数名　　: afDelData() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/12/27 Ver 001 版数を001とする  by 山村
'*            : 2012/10/11 Rev 12.10.1 業務区分の条件を削除 by 井上
'************************************************************************
Dim xSql
Dim xErrNo
Dim xErrMsg

	'ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ　★■★■★■★■★■★　ﾃﾞﾊﾞｯｸﾞ ---s
	call csOutputLogTxt(err.number, "afDelData(mailupdate.asp):ﾃﾞｰﾀ削除", CON_DEBUG,"gmf110")
	'ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ　☆■☆■☆■☆■☆■☆　ﾃﾞﾊﾞｯｸﾞ ---e	

On error resume next

	afDelData=false
	
	xSql = "DELETE FROM M_送信ﾒｰﾙ管理"
	xSql = xSql & " WHERE 企業CD=" & aplngKigyoCd
	xSql = xSql &	" AND 店舗CD=" & aplngTenpoCd
	xSql = xSql &	" AND 仕入先CD=" & aplngShiiresakiCd
	xSql = xSql &	" AND 営業所CD=" & aplngEigyoCd
	xSql = xSql &	" AND ﾒｰﾙｱﾄﾞﾚｽ='" & Request("txtMail") & "'"
	
	objConn.execute xSql
	
	xErrNo=err.number
	xErrMsg=err.Description
	if xErrNo<>0 then
	'ﾒｯｾｰｼﾞ表示
		'ｴﾗｰﾛｸﾞ出力
		call csOutputLogTxt(xErrNo, "afDelData(mailupdate.asp):ﾃﾞｰﾀ削除[" & xErrMsg & "]", "Error","gmf110")
		CALL csInsLog(1,xSql,0,xErrNo,xErrMsg,FALSE)
		call asDisplayMsg(99)
		exit function
	else
		CALL csInsLog(1,xSql,apintRecCont,xErrNo,xErrMsg,FALSE)
	end if
	
	afDelData=true

'HTML作成
%>
<body onload="parent.fraCommand.frmIchiran.submit();parent.fraCommand.frmShinki.submit();">	
</body>
</html>
<%	
end function
%>


<%
Sub asDisplayMsg(pErr)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/12/27 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pErr
	case "1"
		xMsg = "仕入先マスタが削除されています"
	case "2"
		xMsg = "同一設定が既に登録されています"
	case "3"
		xMsg = "他のユーザによりデータが削除されています"
	case else
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select

'HTML作成
%>
<body>

	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center"><td NOWRAP align="center">
		<center><font color="red" ><strong><%=xMsg%></strong></font></center></td></tr>
	</table>
	
</body>
</html>
<%	
end sub
%>

