<%@ Language=VBScript %>
<% Option Explicit %>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名　　: body.asp
'*  機能概要　　　: 明細部の表示
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 11.10.4 新規作成 by 神田
'*                : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="../../../common/ss_subwin.css">
</head>
<%
	Dim apvalTblData()		'検索結果データ
	Dim aplngRcdNum			'レコードナンバー
	Dim aplngTotalData		'検索データ総数
	Dim apintResultFlg      '検索結果フラグ
	'引継項目
	Dim aplngKigyoCd		'企業CD
	Dim aplngHidTenpoCd		'引継店舗CD
	Dim aplngHidBushoCd		'引継部署CD
	Dim apstrDate			'日付
	Dim apstrBaseDate       '基点日
	Dim apstrSessinId		'SESSIONID(WE_ｼﾌﾄ入力)
	Dim apstrCreateDate		'作成日時(WE_ｼﾌﾄ入力)
	Dim apstrKaisiTime		'ｼﾌﾄ開始時間
	Dim apstrDateFrom
	Dim apstrDateTo
	'検索項目
	Dim aplngTenpoCd		'選択店舗CD
	Dim aplngBushoCd		'選択部署CD
	Dim apstrKanriCd		'管理区分CD
	Dim apintSyain_From		'検索条件(社員FROM)
	Dim apintSyain_To		'検索条件(社員TO)
	Dim apstrSyain_Nm		'検索条件(社員名称)

	'シフトカラー
	Const COLOR_SHIFT = "red"
	Const COLOR_SHIFT_TENPO = "blue"
	Const COLOR_SHIFT_OUEN = "orange"
	Const COLOR_YOTEI = "CornflowerBlue"
	Const COLOR_YOTEI_TENPO = "pink"
	Const COLOR_YOTEI_OUEN = "Gold"
	Const COLOR_NULL = "white"
	Const COLOR_B_YOTEI = "LightSteelBlue"
	Const COLOR_B_SHIFT = "PaleGreen"

	aplngKigyoCd    = Request("hidKigyoCd")
	aplngHidTenpoCd = Request("hidTenpoCd")
	aplngHidBushoCd = Request("hidBushoCd")
	aplngTenpoCd    = Request("selTenpo")
	apstrDate       = Request("hidDate")
	apstrBaseDate   = Request("hidBaseDate")
	apstrSessinId   = Request("hidSessionId")
	apstrCreateDate = Request("hidCreateDate")
	apstrKaisiTime  = Request("hidKaisiTime")

	If Request("hidKensakuHoukou") = "" Then
		Call asEditDefault()
	Else
		Call asEditTable()
	End If
%>


<%
Sub asEditDefault()
'************************************************************************
'*  関数名　　: Sub asEditDefault()
'*  機能概要　: ﾃﾞﾌｫﾙﾄ画面作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
%>
	<body>
	</body>
	</html>
<%
End Sub
%>

<%
Sub asEditTable()
'************************************************************************
'*  関数名　　: Sub asEditTable()
'*  機能概要　: ﾃﾞﾌｫﾙﾄ画面作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'*            : Rev 16.4.5  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'************************************************************************
Dim xStartDay
Dim xEndDay
Dim xData()
Dim xCount
Dim xSql
Dim xSubSql
Dim xWorkSql
Dim xIdx

	'◆◆ﾜｰｸ更新処理◆◆
	If Request("hidPhase") = "1" Then
		If Not afWorkUpdate() Then Exit Sub
	End If

	'◆◆引継項目◆◆
	'社員FROM
	If Request("txtFrom") = "" Then
		apintSyain_From = 0
	Else
		apintSyain_From = Ccur(Request("txtFrom"))
	End If
	'社員TO
	If Request("txtTo") = "" Then
		apintSyain_To = 99999999
	Else
		apintSyain_To = Ccur(Request("txtTo"))
	End If
	'社員名称
	If Request("txtKana") = "" Then
		apstrSyain_Nm = ""
	Else
		apstrSyain_Nm = Request("txtKana")
	End If
	'部署CD
	aplngBushoCd = Request("selBusho")
	'管理区分CD
	apstrKanriCd = Request("selKanriKubun")
	If apstrKanriCd <> "" Then
		If InStr(1,apstrKanriCd,"NOSELECT") <> 0 Then
		'選択無しが含まれている場合
			apstrKanriCd = ""
		Else
			apstrKanriCd = Split(apstrKanriCd,",")
		End If
	End If

    If (Request("hidKensakuHoukou") = "0") Then
        'アクセスログの出力
        Call csWriteAccessLog("従業員検索")
    End If


	'◆◆日付取得◆◆
	If Len(apstrDate) = 7 Then
		'YYYY/MMの場合、日付まで取得する
		xSql = "SELECT 締日,月度ﾌﾗｸﾞ,締日PA,月度ﾌﾗｸﾞPA"
		xSql = xSql & "  FROM M_勤怠基本"
		xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
		Select Case cfMkArraySearchData(xSql,xCount,xData,True)
			Case SQL_NG
			'DBｴﾗｰ
				Call csOutputLogTxt(err.number, "asEditTable(body.asp):" & err.Description & "【SQL】" & xSql, "Error","syain_add")
				Call asEditErrorMessage(SQL_NG)
				Exit Sub
			Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
				Call asEditErrorMessage(SQL_DATA_NONE)
				Exit Sub
		End Select
 
		Call csGetGetudoDate(apstrDate,Cint(xData(0,0)),Cint(xData(1,0)),xStartDay,xEndDay)	'月度開始日･終了日取得
		apstrDateFrom = xStartDay			'入力月度の開始日
		apstrDateTo   = xEndDay				'入力月度の終了日
		Call csGetGetudoDate(apstrDate,Cint(xData(2,0)),Cint(xData(3,0)),xStartDay,xEndDay)	'月度開始日･終了日取得
		If apstrDateFrom > xStartDay Then 
			apstrDateFrom = xStartDay
		End if
		If apstrDateTo < xEndDay Then 
			apstrDateTo = xEndDay
		End If
	Else
		apstrDateFrom = Format(DateAdd("d", 0, apstrDate), "yyyy/mm/dd")	'入力日付の開始日
		apstrDateTo   = Format(DateAdd("d", 0, apstrDate), "yyyy/mm/dd")	'入力日付の終了日
	End If

	'◆◆社員ﾏｽﾀからﾃﾞｰﾀ取得◆◆
	'**ｻﾌﾞｸｴﾘの作成**
	If aplngTenpoCd = "NOSELECT" Then
		'対象全店舗(閉店していない)取得
		xSubSql = "SELECT M_店舗.店舗CD"
		xSubSql = xSubSql & "  FROM M_店舗"
		xSubSql = xSubSql & "  LEFT JOIN M_店舗詳細"
		xSubSql = xSubSql & "    ON M_店舗.企業CD = M_店舗詳細.企業CD"
		xSubSql = xSubSql & "   AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
		xSubSql = xSubSql & "  LEFT JOIN M_企業修正"
		xSubSql = xSubSql & "    ON M_店舗.企業CD = M_企業修正.企業CD"
		xSubSql = xSubSql & " WHERE M_店舗.企業CD = " & aplngKigyoCd
		xSubSql = xSubSql & "   AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99'"
		xSubSql = xSubSql & "             THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111)"
		xSubSql = xSubSql & "             ELSE '9999/99/99' END)>='" & apstrBaseDate & "'"
	Else
		xSubSql = aplngTenpoCd
	End If
	'**ｻﾌﾞｸｴﾘの作成**
	xWorkSql = "SELECT 社員CD"
	xWorkSql = xWorkSql & "  FROM WE_ｼﾌﾄ入力"
	xWorkSql = xWorkSql & " WHERE WE_ｼﾌﾄ入力.SESSIONID = '" & apstrSessinId & "'"
	xWorkSql = xWorkSql & "   AND WE_ｼﾌﾄ入力.作成日時 = '" & apstrCreateDate & "'"
	xWorkSql = xWorkSql & " GROUP BY 社員CD"

	'**ﾒｲﾝSQLの作成**
	xSql = "SELECT 社員CD,氏名"
	xSql = xSql & "  FROM M_社員"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 社員CD >= " & apintSyain_From
	xSql = xSql & "   AND 社員CD <= " & apintSyain_To
	xSql = xSql & "   AND 入社年月日 <= '" & apstrDateTo & "'"
	xSql = xSql & "   AND (退社年月日 >= '" & apstrDateFrom & "' OR 退社年月日 IS NULL OR 退社年月日='')"
	If apstrSyain_Nm <> "" Then
		xSql = xSql & "   AND 氏名 LIKE '%" & apstrSyain_Nm & "%'"
	End If
	xSql = xSql & "   AND ("
	xSql = xSql & "         ("
	xSql = xSql & "           ((新店舗開始日 > '" & apstrDateFrom & "' OR 新店舗開始日 IS NULL)"
	xSql = xSql & "             AND M_社員.店舗CD IN (" & xSubSql & "))"
	xSql = xSql & "           OR"
	xSql = xSql & "           (新店舗開始日 < '" & apstrDateTo & "' AND 新店舗CD IN (" & xSubSql & ")"
	xSql = xSql & "         )"
	xSql = xSql & "       ) OR 応援区分=1)"
	If aplngBushoCd <> "NOSELECT" Then
		xSql = xSql & "   AND ("
		xSql = xSql & "         ("
		xSql = xSql & "           ((新店舗開始日 > '" & apstrDateFrom & "' OR 新店舗開始日 IS NULL)"
		xSql = xSql & "             AND M_社員.部署CD IN (" & aplngBushoCd & "))"
		xSql = xSql & "           OR"
		xSql = xSql & "           (新店舗開始日 < '" & apstrDateTo & "' AND 新部署CD IN (" & aplngBushoCd & ")"
		xSql = xSql & "         )"
		xSql = xSql & "       ) OR 応援区分=1)"
	End If
	If IsArray(apstrKanriCd) = True Then
		For xIdx = 0 To Ubound(apstrKanriCd)
			xSql = xSql & "   AND (管理区分  = " & Trim(apstrKanriCd(xIdx))
			xSql = xSql & "     OR 管理区分2 = " & Trim(apstrKanriCd(xIdx))
			xSql = xSql & "     OR 管理区分3 = " & Trim(apstrKanriCd(xIdx)) & ")"
		Next
	End If
	xSql = xSql & "   AND 社員CD NOT IN (" & xWorkSql & ")"
	xSql = xSql & " ORDER BY 社員CD"
	
	'検索開始レコード位置設定
	aplngRcdNum = Request("hidRcdNumber")

	'検索データの取得
	apintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(Request("selHyoujiKensuList")),aplngRcdNum,aplngTotalData,apvalTblData,True)
	Select Case apintResultFlg
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "asEditTable(body.asp):" & err.Description & "【SQL】" & xSql, "Error","syain_add")
			Call asEditErrorMessage(SQL_NG)
			Exit Sub
		Case SQL_DATA_NONE
		'データ無し処理
			Call asEditErrorMessage(SQL_DATA_NONE)
			Exit Sub
		Case SQL_DATA_DEL
		'他ユーザからのデータ削除時の処理
			Call asEditErrorMessage(SQL_DATA_DEL)
			Exit Sub
	End Select

    If (Request("hidKensakuHoukou") = "0") Then
        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("従業員検索")
    End If

	'HTML文作成
	Call asEditHTML()

End Sub
%>

<%
Function afWorkUpdate()
'************************************************************************
'*  関数名　　: Function afWorkUpdate() 
'*  機能概要　: ﾜｰｸ更新処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xCount
Dim xData()
Const CON_SHAIN_CD  = 0
Const CON_SHAIN_NM  = 1
Const CON_SHAIN_KBN = 2
Const CON_KINMU_KBN = 3
Const CON_WORK_TIME = 4
Const CON_TENPO_CD  = 5
Const CON_BUSHO_CD  = 6

On Error Resume Next

	afWorkUpdate = False

	'引継項目
	apstrDateFrom = Request("hidDateFrom")

	'DB接続
	If Not(cfConnectDatabase()) Then
		Call asEditErrorMessage(SQL_NG)
		Exit Function
	End If

	xSql = "SELECT 社員CD"
	xSql = xSql & ",氏名"
	xSql = xSql & ",CASE WHEN 社員区分=0 THEN '社' ELSE CASE WHEN 社員区分=1 THEN 'Ｐ' ELSE 'Ａ' END END AS 区分"
	xSql = xSql & ",NULL AS 勤務区分"
	xSql = xSql & ",NULL AS 労時間"
	xSql = xSql & "," & aplngHidTenpoCd & " AS 店舗CD"
	If aplngHidBushoCd <> "NOSELECT" Then
		xSql = xSql & "," & aplngHidBushoCd & " AS 店舗CD"
	Else
		xSql = xSql & ",CASE WHEN 新店舗開始日 <= '" & apstrDateFrom & "' THEN M_社員.新部署CD ELSE M_社員.部署CD END 部署"
	End If
	xSql = xSql & "  FROM M_社員"
	xSql = xSql & " WHERE 企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND 社員CD = " & Request("hidClickShainCd")
	Select Case cfMkArraySearchData(xSql,xCount,xData,False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afWorkUpdate(body.asp):" & err.Description & "【SQL】" & xSql, "Error","syain_add")
			Call asEditErrorMessage(SQL_NG)
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			Call asEditErrorMessage(SQL_NG)
			Exit Function
	End Select

	'ﾜｰｸ登録処理(E_人員配置に存在するデータで更新)
	xSql = "INSERT INTO WE_ｼﾌﾄ入力"
	xSql = xSql & " SELECT "
	xSql = xSql & "'"  & apstrSessinId & "'"
	xSql = xSql & ",'" & apstrCreateDate & "'"
	xSql = xSql & ","  & aplngKigyoCd
	xSql = xSql & ",ISNULL(E_人員配置F.社員CD," & xData(CON_SHAIN_CD,0) & ")"
	xSql = xSql & ",'" & apstrDateFrom & "'"
	xSql = xSql & ",ISNULL(E_人員配置F.店舗CD," & xData(CON_TENPO_CD,0) & ")"
	xSql = xSql & ",ISNULL(E_人員配置F.部署CD," & xData(CON_BUSHO_CD,0) & ")"
	xSql = xSql & ",E_人員配置F.勤務区分"
	xSql = xSql & ",ISNULL(E_人員配置F.出勤時間,'')"
	xSql = xSql & ",ISNULL(E_人員配置F.退勤時間,'')"
	xSql = xSql & ",E_人員配置F.労働時間"
	xSql = xSql & ",E_人員配置F.人件費"
	xSql = xSql & ",0"
	xSql = xSql & ",0"
	xSql = xSql & ",0"
	xSql = xSql & ",MAX(社員追加順)+1"
	xSql = xSql & "  FROM WE_ｼﾌﾄ入力"
	xSql = xSql & " INNER JOIN E_人員配置F"
	xSql = xSql & "    ON E_人員配置F.企業CD = " & aplngKigyoCd
	xSql = xSql & "   AND E_人員配置F.社員CD = " & xData(CON_SHAIN_CD,0)
	xSql = xSql & "   AND E_人員配置F.年月日 = '" & apstrDateFrom & "'"
	xSql = xSql & " WHERE WE_ｼﾌﾄ入力.SESSIONID = '" & apstrSessinId & "'"
	xSql = xSql & "   AND WE_ｼﾌﾄ入力.作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & " GROUP BY E_人員配置F.社員CD"
	xSql = xSql & "         ,E_人員配置F.店舗CD"
	xSql = xSql & "         ,E_人員配置F.部署CD"
	xSql = xSql & "         ,E_人員配置F.勤務区分"
	xSql = xSql & "         ,E_人員配置F.出勤時間"
	xSql = xSql & "         ,E_人員配置F.退勤時間"
	xSql = xSql & "         ,E_人員配置F.労働時間"
	xSql = xSql & "         ,E_人員配置F.人件費"
	xSql = xSql & " UNION"
	xSql = xSql & " SELECT "
	xSql = xSql & "'"  & apstrSessinId & "'"
	xSql = xSql & ",'" & apstrCreateDate & "'"
	xSql = xSql & ","  & aplngKigyoCd
	xSql = xSql & ","  & xData(CON_SHAIN_CD,0)
	xSql = xSql & ",'" & apstrDateFrom & "'"
	xSql = xSql & ","  & xData(CON_TENPO_CD,0)
	xSql = xSql & ","  & xData(CON_BUSHO_CD,0)
	xSql = xSql & ",NULL"
	xSql = xSql & ",''"
	xSql = xSql & ",''"
	xSql = xSql & ",NULL"
	xSql = xSql & ",NULL"
	xSql = xSql & ",0"
	xSql = xSql & ",0"
	xSql = xSql & ",0"
	xSql = xSql & ",MAX(社員追加順)+1"
	xSql = xSql & "  FROM WE_ｼﾌﾄ入力"
	xSql = xSql & " WHERE SESSIONID = '" & apstrSessinId & "'"
	xSql = xSql & "   AND 作成日時 = '" & apstrCreateDate & "'"
	'SQL実行
	objConn.EXECUTE xSql,xCount
	If err <> 0 Then
		'ｴﾗｰ
		Call csOutputLogTxt(err.number, "afWorkUpdate(body.asp):" & err.Description & "【SQL】" & xSql, "Error","syain_add")
		Call asEditErrorMessage(SQL_NG)
		Exit Function
	End If

	'DB接続解除
	Call cfCloseDatabase()
%>
<script language="JavaScript">
<!--

//読み込み完了時の処理
window.onload = function() {

	//phase
	parent.opener.parent.fraMeisai.document.frmTime.hidPhase.value = 3;

	//明細画面をsubmit処理(再計算処理と同じ)
	parent.opener.parent.fraMeisai.afKeisanNinzu(2);

	//社員を追加させる
//	afAddShainGyo(<%=xData(CON_SHAIN_CD,0)%>,<%=xData(CON_BUSHO_CD,0)%>,'<%=xData(CON_SHAIN_KBN,0)%>','<%=xData(CON_KINMU_KBN,0)%>'
//	,'<%=xData(CON_WORK_TIME,0)%>','<%=xData(CON_SHAIN_NM,0)%>');
}

//-->
</script>
<%
	afWorkUpdate = True

End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
%>
<body>
	
	<% 
	'ページ判定処理
	Select Case apintResultFlg
		Case BUTTON_NONE
		'初回検索時,残りデータ無しの処理
			'検索結果データ表示
			Call asKekkaTbl()%>

<%		Case BUTTON_BACK
		'最後のページのときの処理%>
			<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
				<tr>
					<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
					<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" disabled>
					</td>
				</tr>
			</table>
<%			'検索結果データ表示
			Call asKekkaTbl()

			Call asEditBack()%>

<%		Case BUTTON_BOTH
		'途中のページのときの処理%>
			<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
				<tr>
					<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" onclick="beforedata.submit();"></td>
					<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
				</tr>
			</table>
<%			'検索結果データ表示
			Call asKekkaTbl()
			Call asEditBack()
			Call asEditNext()%>
			</form>

<%		Case BUTTON_NEXT%>
			<table WIDTH="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
				<tr>
					<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="前のデータ" id="button1" name="button1" disabled>
					</td>
					<td NOWRAP align="center" height="27px" valign="top">
					<input type="button" value="次のデータ" id="button1" name="button1" onclick="nextdata.submit();"></td>
				</tr>
			</table>
<%			'検索結果データ表示
			Call asKekkaTbl()
			Call asEditNext()%>

<%	End Select%>


<%	'JavaScript関数
	Call asMakeJavaScript()%>

	</body>
</html>
<%
End Sub
%>

<%
Sub asMakeJavaScript()
'************************************************************************
'*  関数名　　: Sub asMakeJavaScript() 
'*  機能概要　: JavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
%>
<script language="JavaScript">
<!--

//社員CDクリック時処理
function asLoad(vShainCd){

	document.frmClick.hidClickShainCd.value = vShainCd;
	document.frmClick.submit();
}

//行追加処理
function afAddShainGyo(vShainCd , vBushoCd , vShainKbn , vKinmuKbn , vWorkTime , vShainNm){

//社員ﾃｰﾌﾞﾙ
var xTable = parent.opener.document.getElementById("idTblShain");

	//行追加
	var xRow_count = xTable.rows.length;
	var xTr = xTable.insertRow(xRow_count);
	var xRow = xRow_count/2;

	//背景色などの判断
	var xTempColor = '<%=GE_TABLE_FIELD%>';
	var xOuen
	var apstrDisable
	var apstrCheck

	xTr.style.background = xTempColor;

	//列追加
	//①社員コード
	var xTd = xTr.insertCell(0);
	var xStr
	xStr = '<font style="text-align:right;">' + vShainCd + '</font>';
    xStr = xStr + '<input type="hidden" name="hidOuen' + xRow + '" value="' + xOuen + '">'
    xStr = xStr + '<input type="hidden" name="hidSyaiCd' + xRow + '" value="' + vShainCd + '">'
    xStr = xStr + '<input type="hidden" name="hidTenpo' + xRow + '" value="<%=aplngHidTenpoCd%>">'
    if ('<%=aplngHidBushoCd%>' == 'NOSELECT'){
		xStr = xStr + '<input type="hidden" name="hidBusyo' + xRow + '" value="' + vBushoCd + '">'
    }else{
		xStr = xStr + '<input type="hidden" name="hidBusyo' + xRow + '" value="<%=aplngHidBushoCd%>">'
    }
	xStr = xStr + '<input type="hidden" name="hidDay' + xRow + '" value="<%=apstrDateFrom%>">'
	
	xTd.innerHTML = xStr;
	xTd.align   = 'right';

	//②社員区分
	var xTd = xTr.insertCell(1);
	xTd.innerHTML = '<font style="text-align:center;">' + vShainKbn + '</font>';
	xTd.align   = 'center';
	xTd.rowSpan = 2;

	//③出勤CheckBox
	var xTd = xTr.insertCell(2);
	xStr = '<input type="checkbox" name="hidKinKbn' + xRow + '" value="' + vKinmuKbn + '" ';
	xStr = xStr + apstrDisable + ' onclick="afKinmuKbn(' + xRow + ');afAutoKinmSet(' + xRow + ');" ' + apstrCheck + ' >';
	xTd.innerHTML = xStr;
	xTd.align   = 'center';
	xTd.rowSpan = 2;

	//④労働時間
	var xTd = xTr.insertCell(3);
	if (vWorkTime == 'Null' || vWorkTime == ''){
		xStr = '&nbsp;';
	}else{
		xStr = vWorkTime;
	}
	xTd.innerHTML = xStr;
	xTd.align   = 'right';
	xTd.rowSpan = 2;
	xTd.id = 'idTime' + xRow;

	//行追加
	var xTr = xTable.insertRow(xRow_count + 1);
	xTr.style.background = xTempColor;
	//⑤社員名
	var xTd = xTr.insertCell(0);
	xTd.innerHTML = vShainNm;
	xTd.align   = 'left';


//時間ﾃｰﾌﾞﾙ
var xTable = parent.opener.document.getElementById("idTblTime");

	//行追加
	var xRow_count = xTable.rows.length;
	var xTr = xTable.insertRow(xRow_count);
	var xRow = xRow_count/2;
	xTr.height = '17px';
	xTr.align  = 'center';

	//列追加
	//①時間(予定)
	var jIdx
	var jIndex
	for (jIdx = 0; jIdx < 24; jIdx++){

		var xTd = xTr.insertCell(jIdx);
		xStr = '<table height="100%" width="100%">';
		xStr = xStr + '<tr>';
		for (jIndex = 0; jIndex < 4; jIndex++){
			xStr = xStr + '<td width="25%" bgcolor="<%=COLOR_NULL%>">';
			xStr = xStr + '<input type="hidden" name="hidYoteiCel' + xRow + '" value="0">';
			xStr = xStr + '</td>';
		}
		xStr = xStr + '</tr>';
		xStr = xStr + '</table>';
		xTd.innerHTML = xStr;
		xTd.width = '4%';
		xTd.style.cursor = 'text';
		xTd.style.background = '<%=COLOR_B_YOTEI%>';
	}

	//②応援
	//応援判定
	var xstrTemp = '&nbsp;';
	var xTempColor = '<%=GE_TABLE_FIELD%>';
	
	var xTd = xTr.insertCell(jIdx);
	xTd.innerHTML = xstrTemp;
	xTd.style.background = xTempColor;
	xTd.rowSpan = 2;
	
	//行追加
	var xTr = xTable.insertRow(Number(xRow_count + 1));
	var xTime = <%=apstrKaisiTime%>;
	xTr.height = '17px';
	xTr.align  = 'center';
	
	//③時間(ｼﾌﾄ)
	for (jIdx = 0; jIdx < 24; jIdx++){

		var xTd = xTr.insertCell(jIdx);
		xStr = '<table height="100%" width="100%">';
		xStr = xStr + '<tr>';
		for (jIndex = 0; jIndex < 4; jIndex++){

			xTime = xTime + 0.25;
			if (xTime >= 24){
				xTime = 0;
			}
			xStr = xStr + '<td  width="25%" id="cel' + xRow + '" alt="' + xRow + '" bgcolor="<%=COLOR_NULL%>"';
			xStr = xStr + ' onMouseDown="hidRow.value=' + xRow + ';hidCol.value=' + (jIndex+jIdx*4) + ';"';
			xStr = xStr + ' onMouseUp="afCheckMouse(' + xRow + ',' + (jIndex+jIdx*4) + ');"';
			xStr = xStr + ' onMouseOver="window.status=' + String.fromCharCode(39) + vShainNm + '(' + afTime(xTime) + ')' + String.fromCharCode(39) + ';">';
			xStr = xStr + '<input type="hidden" style="width:100%"name="hidcel' + xRow + '" value="">';
			xStr = xStr + '</td>';
		}
		xStr = xStr + '</tr>';
		xStr = xStr + '</table>';
		xTd.innerHTML = xStr;
		xTd.width = '4%';
		xTd.style.cursor = 'default';
		xTd.style.background = '<%=COLOR_B_SHIFT%>';
	}

	//件数を追加
	parent.opener.document.frmTime.hidMaxRow.value = eval(parent.opener.document.frmTime.hidMaxRow.value) + eval(1);

}

//時間Format
function afTime(vTime){

	var jReturn = afRight("00" + String(Math.floor(vTime)),2) + ":" + afRight("00" + String((vTime - Math.floor(vTime))*60),2);
	return jReturn;
}

//Right関数
function afRight(vObject,vLength)
{
var jLength = vObject.length;

	return ( vObject.substring(jLength-vLength,jLength) );
}

//-->
</script>
<%
End Sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xIdx

	%>
	<table WIDTH="240px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr align="center">
		<td NOWRAP bgcolor="<% = SUBWIN_TABLE_TITLE %>" height="15px">
			<font color="white">件数：</font>
			<font color="white"><strong><% = aplngTotalData %></strong></font>
			<font color="white">
			件（<% = aplngRcdNum/CInt(Request("selHyoujiKensuList"))+1%> / <% = (aplngTotalData + CInt(Request("selHyoujiKensuList"))-1)\CInt(Request("selHyoujiKensuList")) %>ページ）
			</font>
		</td>
	</tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="240px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="55px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<font color="white">コード</font>
		</td>
		<td width="200px" height="15px" align="center" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<font color="white">氏名</font>
		</td>
	</tr>
<%For xIdx = 0 To ubound(apvalTblData,2)%>
	<tr bgcolor="<% = SUBWIN_TABLE_FIELD %>">
		<!--社員CD-->
		<td width="55px" align="right">
			<a href="JavaScript:asLoad(<%=apvalTblData(0,xIdx)%>);"><% = apvalTblData(0,xIdx) %></a>
		</td>
		<!--社員名称-->
		<td width="200px">
			<a href="JavaScript:asLoad(<%=apvalTblData(0,xIdx)%>);"><% = cfSetSpace(apvalTblData(1,xIdx)) %></a>
		</td>
	</tr>
<%Next%>
	</table>
	<form action="body.asp" method="post" name="frmClick" target="fraBody">
		<input type="hidden" name="hidPhase" value="1">
		<input type="hidden" name="hidClickShainCd">
		<input type="hidden" name="hidKigyoCd"         value="<%= Request("hidKigyoCd") %>">
		<input type="hidden" name="hidTenpoCd"         value="<%= Request("hidTenpoCd") %>">
		<input type="hidden" name="hidBushoCd"         value="<%= Request("hidBushoCd") %>">
		<input type="hidden" name="hidSessionId"       value="<%= Request("hidSessionId")%>">
		<input type="hidden" name="hidCreateDate"      value="<%= Request("hidCreateDate")%>">
		<input type="hidden" name="hidKaisiTime"       value="<%= Request("hidKaisiTime") %>">
		<input type="hidden" name="hidDateFrom"        value="<%= apstrDateFrom %>">
		<input type="hidden" name="selTenpo"           value="<%= Request("selTenpo") %>">
		<input type="hidden" name="hidKensakuHoukou"   value="0">
		<input type="hidden" name="hidRcdNumber"       value="0">
		<input type="hidden" name="selHyoujiKensuList" value="<%= Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom"            value="<%= Request("txtFrom") %>">
		<input type="hidden" name="txtTo"              value="<%= Request("txtTo") %>">
		<input type="hidden" name="txtKana"            value="<%= Request("txtKana") %>">
		<input type="hidden" name="selBusho"           value="<%= Request("selBusho") %>">
		<input type="hidden" name="selKanriKubun"      value="<%= Request("selKanriKubun") %>">
		<input type="hidden" name="hidDate"            value="<%= apstrDate %>">
		<input type="hidden" name="hidBaseDate"        value="<%= Request("hidBaseDate") %>">
	</form>
<%
End Sub
%>

<%
Sub asEditBack()
'************************************************************************
'*  関数名　　: Sub asEditBack()
'*  機能概要　: 前のボタン用引継項目
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
%>
	<form action="body.asp" method="post" name="beforedata" target="fraBody">
		<input type="hidden" name="selTenpo"           value="<%= Request("selTenpo") %>">
		<input type="hidden" name="hidKigyoCd"         value="<%= Request("hidKigyoCd") %>">
		<input type="hidden" name="hidTenpoCd"         value="<%= Request("hidTenpoCd") %>">
		<input type="hidden" name="hidBushoCd"         value="<%= Request("hidBushoCd") %>">
		<input type="hidden" name="hidSessionId"       value="<%= Request("hidSessionId")%>">
		<input type="hidden" name="hidCreateDate"      value="<%= Request("hidCreateDate")%>">
		<input type="hidden" name="hidKaisiTime"       value="<%= Request("hidKaisiTime") %>">
		<input type="hidden" name="hidKensakuHoukou"   value="2">
		<input type="hidden" name="hidRcdNumber"       value="<%= aplngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<%= Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom"            value="<%= Request("txtFrom") %>">
		<input type="hidden" name="txtTo"              value="<%= Request("txtTo") %>">
		<input type="hidden" name="txtKana"            value="<%= Request("txtKana") %>">
		<input type="hidden" name="selBusho"           value="<%= Request("selBusho") %>">
		<input type="hidden" name="selKanriKubun"      value="<%= Request("selKanriKubun") %>">
		<input type="hidden" name="hidDate"            value="<%= apstrDate %>">
		<input type="hidden" name="hidBaseDate"        value="<%= Request("hidBaseDate") %>">
	</form>
<%
End Sub
%>

<%
Sub asEditNext()
'************************************************************************
'*  関数名　　: Sub asEditNext()
'*  機能概要　: 次のボタン用引継項目
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
%>
	<form action="body.asp" method="post" name="nextdata" target="fraBody">
		<input type="hidden" name="selTenpo"           value="<%= Request("selTenpo") %>">
		<input type="hidden" name="hidKigyoCd"         value="<%= Request("hidKigyoCd") %>">
		<input type="hidden" name="hidTenpoCd"         value="<%= Request("hidTenpoCd") %>">
		<input type="hidden" name="hidBushoCd"         value="<%= Request("hidBushoCd") %>">
		<input type="hidden" name="hidSessionId"       value="<%= Request("hidSessionId")%>">
		<input type="hidden" name="hidCreateDate"      value="<%= Request("hidCreateDate")%>">
		<input type="hidden" name="hidKaisiTime"       value="<%= Request("hidKaisiTime") %>">
		<input type="hidden" name="hidKensakuHoukou"   value="1">
		<input type="hidden" name="hidRcdNumber"       value="<%= aplngRcdNum %>">
		<input type="hidden" name="selHyoujiKensuList" value="<%= Request("selHyoujiKensuList") %>">
		<input type="hidden" name="txtFrom"            value="<%= Request("txtFrom") %>">
		<input type="hidden" name="txtTo"              value="<%= Request("txtTo") %>">
		<input type="hidden" name="txtKana"            value="<%= Request("txtKana") %>">
		<input type="hidden" name="selBusho"           value="<%= Request("selBusho") %>">
		<input type="hidden" name="selKanriKubun"      value="<%= Request("selKanriKubun") %>">
		<input type="hidden" name="hidDate"            value="<%= apstrDate %>">
		<input type="hidden" name="hidBaseDate"        value="<%= Request("hidBaseDate") %>">
	</form>
<%
End Sub
%>

<%
Sub asEditErrorMessage(vErrorCd)
'************************************************************************
'*  関数名　　: Sub asEditErrorMessage() 
'*  機能概要　: ｴﾗｰﾒｯｾｰｼﾞ作成HTML
'*  引数　　　: vErrorCd : ｴﾗｰｺｰﾄﾞ
'*  備考　　　: 
'*  更新履歴　: Rev 11.10.4 新規作成 by 神田
'************************************************************************
Dim xErrorMessage

	Select Case vErrorCd

		Case SQL_DATA_NONE
			xErrorMessage = "検索データはありませんでした"

		Case SQL_DATA_DEL
			xErrorMessage = "ユーザによりデータが削除されています<br>検索をやり直してください"

		Case SQL_NG
			xErrorMessage = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	End Select
%>
<body>
	<center>
		<strong><font color="red"><%= xErrorMessage %></font></strong>
	</center>
</body>
</html>
<%
End Sub
%>
