<%@ Language=VBScript %>
<% Option Explicit %>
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
<link rel="StyleSheet" type="text/css" href="<%= Master_StyleSheet %>">
</head>

<%
	Dim aplngComType			'利用区分
	Dim aplngKigyoCd			'企業CD/仕入先CD
	Dim aplngTenpoCd			'店舗CD/営業所CD
	Dim apSelKigyoCd			'選択企業CD
	Dim apstrDateG_F			'基点日
	Dim aplngGyotaiTenpoFlg		'業態/店舗FLG
	Dim apSelGyotaiTenpoCd		'選択業態/店舗CD
	Dim apintTenpoKbn			'店舗区分
	Dim apstrDataTbl()			'取得データ配列
	Dim aplngDataCnt			'取得データ件数
	Dim aplngDefaultCd			'初期設定
	Dim apintHattyubunruiDelTenpoFlg '発注分類店舗削除フラグ

	Call asMain()

Sub asMain()
	
	aplngComType = Session("wk_ComType")
	
	aplngKigyoCd = Session("wk_ComCD")
	
	apSelKigyoCd = Request("selKigyoCd")
	If apSelKigyoCd = "" Then
		apSelKigyoCd = "0"
	End If
	
	aplngTenpoCd = Request("selTenpoCd")
	If aplngTenpoCd = "" Then
		aplngTenpoCd = "0"
	End If
	
	apintTenpoKbn = Request("hidTenpoKbn")
	If apintTenpoKbn = "" Then
		apintTenpoKbn = "1"
	End If
	
	apstrDateG_F = Request("hifDateG_F")
	If aplngDefaultCd = "" Then
		aplngDefaultCd = "NOSELECT"
	End If
	
	aplngGyotaiTenpoFlg = Request("hidGyotaiTenpoFlg")
	If aplngGyotaiTenpoFlg = "0" Then
		apSelGyotaiTenpoCd = Request("selTenpoCd")
	Else
		apSelGyotaiTenpoCd = Request("selGyotaiCd")
		aplngGyotaiTenpoFlg = "1"
	End If
	If apSelGyotaiTenpoCd = "" Then
		apSelGyotaiTenpoCd = "0"
	End If
	
	aplngDefaultCd = Request("hidHacchuCd")
	If aplngDefaultCd = "" Then
		aplngDefaultCd = "0"
	End If

	If not(cfConnectDatabase) then
		Exit Sub
	End If
	
	'発注分類店舗削除対象判断（店舗ログイン時）
	apintHattyubunruiDelTenpoFlg = 0
	If CStr(aplngComType)<>CStr(CON_SIIRE) and apintTenpoKbn = "0" and aplngGyotaiTenpoFlg ="1"Then
		If afHattyubunruiTenpoDelTaisyo = False Then
			Exit sub
		End If
	end if
	
	'データ抽出
	If afGetIFrameData = False Then
		Exit sub
	End If

	Call asCreateHTML()
	Call cfCloseDatabase
End Sub
%>

<%
Function afGetIFrameData()
'************************************************************************
'*  関数名　　: function afGetIFrameData() 
'*  機能概要　: インラインフレーム表示用情報を取得
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: Rev 11.6.28 新規作成 by oisi
'*            : Rev 12.7.24 店舗の更新制御（削除のみ許可）をできる機能追加対応  by tamura
'************************************************************************
	Dim xSql
	Dim xResult
	
	afGetIFrameData = False
	
	xSql = Empty
 	If CStr(aplngComType)=CStr(CON_SIIRE) Then
		'仕入先ログイン時
		If aplngGyotaiTenpoFlg = "0" Then
			'仕入先---店舗用
			xSql = xSql & " SELECT DISTINCT M_発注分類.発注分類CD,M_発注分類.発注分類CD,"
			xSql = xSql & " M_発注分類.発注分類名称,MAX(M_ｵｰﾀﾞﾌﾞｯｸ.更新日付) AS 最終更新日"
			xSql = xSql & " FROM M_企業仕入先"
			xSql = xSql & " INNER JOIN M_発注分類 ON M_企業仕入先.企業CD = M_発注分類.企業CD"
			xSql = xSql & " INNER JOIN M_企業 ON M_発注分類.企業CD = M_企業.企業CD"
			xSql = xSql & " INNER JOIN M_店舗 ON M_発注分類.企業CD = M_店舗.企業CD"
			xSql = xSql & "  AND M_発注分類.店舗CD = M_店舗.店舗CD"
			xSql = xSql & " LEFT JOIN M_ｵｰﾀﾞﾌﾞｯｸ ON M_発注分類.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD"
			xSql = xSql & "  AND M_発注分類.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
			xSql = xSql & "  AND M_発注分類.発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
			xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_発注分類.企業CD = M_店舗詳細.企業CD AND M_発注分類.店舗CD = M_店舗詳細.店舗CD "
			xSql = xSql & " LEFT JOIN M_企業修正 ON M_発注分類.企業CD = M_企業修正.企業CD "
			xSql = xSql & " WHERE M_企業仕入先.仕入先CD = " & aplngKigyoCd
			xSql = xSql & " AND M_企業仕入先.企業CD = " & apSelKigyoCd
			xSql = xSql & " AND M_発注分類.店舗CD = " & apSelGyotaiTenpoCd
			xSql = xSql & " AND "
			xSql = xSql & " (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
			xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
			xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrDateG_F & "' "
			xSql = xSql & " GROUP BY M_発注分類.発注分類CD, M_発注分類.発注分類名称"
			xSql = xSql & " ORDER BY M_発注分類.発注分類CD"
		Else
			xSql = xSql & " SELECT DISTINCT M_業態発注分類.発注分類CD,M_業態発注分類.発注分類CD,"
			xSql = xSql & " M_業態発注分類.発注分類名称,MAX(M_業態ｵｰﾀﾞﾌﾞｯｸ.更新日付) AS 最終更新日"
			xSql = xSql & " FROM M_企業仕入先"
			xSql = xSql & " INNER JOIN M_業態発注分類 ON M_企業仕入先.企業CD = M_業態発注分類.企業CD"
			xSql = xSql & " INNER JOIN M_企業 ON M_業態発注分類.企業CD = M_企業.企業CD"
			xSql = xSql & " INNER JOIN M_業態 ON M_業態発注分類.企業CD = M_業態.企業CD"
			xSql = xSql & "  AND M_業態発注分類.業態CD = M_業態.業態CD"
			xSql = xSql & " LEFT JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ ON M_業態発注分類.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD"
			xSql = xSql & "  AND M_業態発注分類.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD"
			xSql = xSql & "  AND M_業態発注分類.発注分類CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
			xSql = xSql & " WHERE M_企業仕入先.仕入先CD = " & aplngKigyoCd
			xSql = xSql & " AND M_企業仕入先.企業CD = " & apSelKigyoCd
			xSql = xSql & " AND M_業態発注分類.業態CD = " & apSelGyotaiTenpoCd
			xSql = xSql & " GROUP BY M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称"
			xSql = xSql & " ORDER BY M_業態発注分類.発注分類CD"
		End If
 	Else
	'企業ログイン時
		If (apintTenpoKbn = "1") Then
		'本部
			If aplngGyotaiTenpoFlg = "0" Then
				xSql = xSql & " SELECT DISTINCT M_発注分類.発注分類CD,M_発注分類.発注分類CD,"
				xSql = xSql & " M_発注分類.発注分類名称,MAX(M_ｵｰﾀﾞﾌﾞｯｸ.更新日付) as 最終更新日"
				xSql = xSql & " FROM M_発注分類"
				xSql = xSql & " INNER JOIN M_企業 ON M_発注分類.企業CD = M_企業.企業CD"
				xSql = xSql & " INNER JOIN M_店舗 ON M_発注分類.企業CD = M_店舗.企業CD AND M_発注分類.店舗CD = M_店舗.店舗CD"
				xSql = xSql & " LEFT  JOIN M_ｵｰﾀﾞﾌﾞｯｸ ON M_発注分類.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD AND M_発注分類.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD" 
				xSql = xSql & "  AND M_発注分類.発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
				xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD "
				xSql = xSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD "
				xSql = xSql & " WHERE M_発注分類.企業CD = " & aplngKigyoCd
				xSql = xSql & " AND M_発注分類.店舗CD = " & apSelGyotaiTenpoCd
				xSql = xSql & " AND "
				xSql = xSql & " (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
				xSql = xSql & " THEN CONVERT(VARCHAR,DATEADD(MONTH,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
				xSql = xSql & " ELSE '9999/99/99' END)>='" & apstrDateG_F & "' "
				xSql = xSql & " GROUP BY M_発注分類.発注分類CD,M_発注分類.発注分類名称"
				xSql = xSql & " ORDER BY M_発注分類.発注分類CD"
			Else
				xSql = xSql & " SELECT DISTINCT M_業態発注分類.発注分類CD,M_業態発注分類.発注分類CD,"
				xSql = xSql & " M_業態発注分類.発注分類名称,MAX(M_業態ｵｰﾀﾞﾌﾞｯｸ.更新日付) as 最終更新日"
				xSql = xSql & " FROM M_業態発注分類"
				xSql = xSql & " INNER JOIN M_企業 ON M_業態発注分類.企業CD = M_企業.企業CD"
				xSql = xSql & " INNER JOIN M_業態 ON M_業態発注分類.企業CD = M_業態.企業CD AND M_業態発注分類.業態CD = M_業態.業態CD"
				xSql = xSql & " LEFT  JOIN M_業態ｵｰﾀﾞﾌﾞｯｸ ON M_業態発注分類.企業CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.企業CD AND M_業態発注分類.業態CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.業態CD"
				xSql = xSql & "  AND M_業態発注分類.発注分類CD = M_業態ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
				xSql = xSql & " WHERE M_業態発注分類.企業CD = " & aplngKigyoCd
				xSql = xSql & " AND M_業態発注分類.業態CD = " & apSelGyotaiTenpoCd
				xSql = xSql & " GROUP BY M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称"
				xSql = xSql & " ORDER BY M_業態発注分類.発注分類CD"
			End If
		Else
		'店舗		
			xSql = xSql & " SELECT DISTINCT M_発注分類.発注分類CD,M_発注分類.発注分類CD,"
			xSql = xSql & " M_発注分類.発注分類名称,MAX(M_ｵｰﾀﾞﾌﾞｯｸ.更新日付) as 最終更新日"
			xSql = xSql & " FROM M_発注分類"
			xSql = xSql & " INNER JOIN M_企業 ON M_発注分類.企業CD = M_企業.企業CD"
			xSql = xSql & " INNER JOIN M_店舗 ON M_発注分類.企業CD = M_店舗.企業CD"
			xSql = xSql & "  AND M_発注分類.店舗CD = M_店舗.店舗CD"
			xSql = xSql & " LEFT JOIN M_ｵｰﾀﾞﾌﾞｯｸ ON M_発注分類.企業CD = M_ｵｰﾀﾞﾌﾞｯｸ.企業CD"
			xSql = xSql & "  AND M_発注分類.店舗CD = M_ｵｰﾀﾞﾌﾞｯｸ.店舗CD"
			xSql = xSql & "  AND M_発注分類.発注分類CD = M_ｵｰﾀﾞﾌﾞｯｸ.発注分類CD"
			xSql = xSql & " WHERE M_発注分類.企業CD = " & aplngKigyoCd
			xSql = xSql & "  AND M_発注分類.店舗CD = " & aplngTenpoCd
			if apintHattyubunruiDelTenpoFlg = 1 then
			'発注分類店舗削除対象
				xSql = xSql & "  AND M_発注分類.発注分類CD IN "
				xSql = xSql & "  (SELECT 発注分類CD FROM M_発注分類店舗削除 "
				xSql = xSql & "   WHERE M_発注分類店舗削除.企業CD = " & aplngKigyoCd
				xSql = xSql & "   AND M_発注分類店舗削除.店舗CD = " & aplngTenpoCd
				xSql = xSql & "   ) "
			end if
			xSql = xSql & " GROUP BY M_発注分類.発注分類CD,M_発注分類.発注分類名称"
			xSql = xSql & " ORDER BY M_発注分類.発注分類CD"
		End If
	End If
	
	xResult = cfMkArraySearchData(xSql, aplngDataCnt, apstrDataTbl, false)
	Select Case xResult
	Case SQL_SUCCESS
	Case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		Redim apstrDataTbl(3, 0)
		apstrDataTbl(0, 0) = "0"
		apstrDataTbl(1, 0) = "0"
		apstrDataTbl(2, 0) = ""
		apstrDataTbl(3, 0) = ""
		If CStr(aplngComType)<>CStr(CON_SIIRE) And apintTenpoKbn <> "1" Then
			'店舗ﾛｸﾞｲﾝ時
			Call asDisplayMsg(6)
			Exit Function
		End If
	Case Else
		Call csOutputLogtxt(xResult, Err.Description & "：" & xSql, "Error", SESSION("PROCID"))
		Call asDisplayMsg(99)
		Exit Function
	End Select

	afGetIFrameData = True
	
	Exit Function
End Function
%>

<%
Sub asCreateHTML()

	Dim xIdx

%>
<script language="JavaScript">
<!--//
function asSetValue(apValue) {
	if (apValue!=0) {
		var jAry;
		jAry = apValue.split(",");
		parent.document.frmKensaku.selHacchu.value = jAry[0];
		parent.document.frmKensaku.selKoshinDate.value = jAry[1];
		asSetTaishoDate(jAry[1]);
	}
}
function asSetTaishoDate(apDate) {
	if (apDate=="") {
		parent.document.frmKensaku.Taisyo_Year.value=0;
		parent.document.frmKensaku.Taisyo_Month.value=0;
		parent.document.frmKensaku.Taisyo_Day.value=0;
		parent.afGetYoubi();
	} else {
		parent.document.frmKensaku.Taisyo_Year.value=apDate.substr(0,4);
		parent.document.frmKensaku.Taisyo_Month.value=apDate.substr(5,2);
		parent.document.frmKensaku.Taisyo_Day.value=apDate.substr(8,2);
		parent.afGetYoubi();
	}
}
//-->
</script>
<html>
	<body onload="asSetValue('<%=apstrDataTbl(1, 0) & "," & apstrDataTbl(3, 0)%>');" style="margin:0px; padding:0px;">
	<form name="frmDbr">
		<table border="0" cellspacing="0" cellpadding="0" align="left" height="100%" width="100%" bgcolor="<%=GG_TABLE_FIELD%>"
		 style="margin:0px; padding:0px;">
		<tr>
			<td>
				<select name="selHacchubunrui" style="width:100%" onchange="asSetValue(this.value);">
				<%	If aplngDataCnt = 0 Then Response.Write "<option value='0'></option>" %>
				<%	For xIdx = 0 To aplngDataCnt - 1 %>
				<%		If CStr(apstrDataTbl(0, xIdx)) = CStr(aplngDefaultCd) Then %>
					<option value="<%=apstrDataTbl(1, xIdx) & "," & apstrDataTbl(3, xIdx)%>" selected><%=apstrDataTbl(2, xIdx)%></option>
				<%		Else %>
					<option value="<%=apstrDataTbl(1, xIdx) & "," & apstrDataTbl(3, xIdx)%>"><%=apstrDataTbl(2, xIdx)%></option>
				<%		End If %>
				<%	Next %>
				</select>
			</td>
			<input type="hidden" name="selHacchu" value="<%=Request("hidHacchuCd")%>">
		</tr>
		</table>
	</form>
	</body>
</html>
<%
End Sub
%>

<%
Sub asDisplayMsg(vErrorMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: vErrorMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.6.28 新規作成 by 神田
'************************************************************************
%>
<script language="JavaScript">
<!--//

	parent.iframeGotoError(<%=vErrorMsgCd%>);
//-->
</script>
<%
End sub
%>
<%
function afHattyubunruiTenpoDelTaisyo()
'************************************************************************
'*  関数名　　: function afHattyubunruiTenpoDelTaisyo() 
'*  機能概要　: 発注分類管理対象企業判断
'*  引数　　　: 無し
'*  戻り値　　: True: 正常 False: 異常
'*  備考　　　:
'*  更新履歴　: Rev 12.7.24 新規作成 by tamura
'************************************************************************
Dim xResultFlg
Dim xTblData()
Dim xTotalData

	afHattyubunruiTenpoDelTaisyo = False

	'SQL文作成

	xStr ="SELECT 企業CD "
	xStr = xStr & " FROM MNT_発注分類管理 "
	xStr = xStr & " where 企業CD =" & aplngKigyoCd


	'検索データの取得
	xResultFlg = cfMkArraySearchData(xStr,xTotalData,xTblData,false)
	select case xResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理 
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number, "afHattyubunruiTenpoDelTaisyo(iframe_hacchubunrui.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf260")
		call asDisplayMsg(99)
		Exit Function
	case else
		apintHattyubunruiDelTenpoFlg = 1
	end select	
	
	afHattyubunruiTenpoDelTaisyo = true

	Exit Function
End function
%>