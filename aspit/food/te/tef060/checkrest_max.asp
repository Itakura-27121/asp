<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Charset = "Shift_JIS"%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="const.asp"-->
<%
'************************************************************************
'*	ファイル名　: checkrest_max.asp
'*  機能概要　　: 更新ボタン押下時の、休憩回数チェック処理
'*  備考　　　　:
'*  更新履歴　　: Rev 12.9.14 新規作成 by 神田
'*  　　　　    : Rev 14.9.22 勤怠シフト改修三次(INCLUDE) by 内田
'************************************************************************


	'メイン
	Call asMain()
%>

<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: 休憩回数チェックメイン処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.14 新規作成 by 神田
'************************************************************************
Dim xMaxRow
Dim xShiftTime
Dim xLoopRow
Dim xTimeArray
Dim xTimeData()	'選択時間配列
Dim xIdx
Dim xCount


	'更新件数
	xMaxRow = Request("hidMaxRow")
	'シフト開始時間
	xShiftTime = Request("hidShiftTime")
	'件数
	xCount = -1

	For xLoopRow = 0 To xMaxRow
		'初期化
		Erase xTimeData
		'タイムテーブル
		xTimeArray = Split(Request("hidcel" & xLoopRow),",")
		'タイムテーブルから時間配列を取得
		Call asSetTimeData(xTimeArray , xShiftTime , xTimeData)

		'件数セット
		If cfArrayCount(xTimeData,2) > 0 Then
			xCount = xCount + 1
		End If
		For xIdx = 0 To cfArrayCount(xTimeData,2) - 1
%>
			<input type="hidden" name="hidRestCheckMax3S_<%=xCount%>" value="<%= xTimeData(P_CON_TIME_START, xIdx) %>">
			<input type="hidden" name="hidRestCheckMax3E_<%=xCount%>" value="<%= xTimeData(P_CON_TIME_END, xIdx) %>">
<%
		Next
	Next%>
			<input type="hidden" name="hidRestCheckMax_Count" value="<%= xCount %>">
			<input type="hidden" id="hidRestCheckMax_Flag"    value="">
<%
	Call asJavaScript_CheckRestMax()

End Sub
%>

<%
Sub asJavaScript_CheckRestMax()
'************************************************************************
'*  関数名　　: Sub asJavaScript_CheckRestMax()
'*  機能概要　: 休憩回数チェックのJavaScript関数
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.9.14 新規作成 by 神田
'************************************************************************
%>
<script Language="JavaScript">
<!--

//読込処理
$(function () {

	//休憩最大回数チェック
	if (asCheckRestMax_AtAjax()==false){
		$('#hidRestCheckMax_Flag').val('1');
		return false;
	}

})


function asCheckRestMax_AtAjax(){

var jRestCheckArray = [];
var jCount;
var jIdx;

	//休憩3回ﾁｪｯｸ用配列の作成
	for (jCount = 0; jCount <= $('[name=hidRestCheckMax_Count]').val(); jCount++){
		//初期化
		jRestCheckArray = [];
		//配列作成
		for (jIdx = 0; jIdx < $('[name=hidRestCheckMax3S_' + jCount + ']').length; jIdx++){
			jStart = $('[name=hidRestCheckMax3S_' + jCount + ']:eq(' + jIdx + ')').val();
			jEnd   = $('[name=hidRestCheckMax3E_' + jCount + ']:eq(' + jIdx + ')').val();
			jRestCheckArray.push([jStart,jEnd]);
		}
		//入力チェック処理
		if (afCheckRestMax3(jRestCheckArray)==false){
			return false;
		}
	}
	return true;
}


//-->
</script>
<%
End Sub
%>