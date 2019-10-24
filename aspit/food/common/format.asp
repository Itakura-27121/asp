<!-- Revision 1.0.0 2002/01/11 format -->

<%
function Format(xValue,xFormat)
'************************************************************************
'*  関数名　　: function Format()
'*  版数　　　: 001
'*  機能概要　: 指定されたﾌｫｰﾏｯﾄで値を返す
'*  引数　　　: xValue:値, xFormat:ﾌｫｰﾏｯﾄ方式
'*  戻り値　　: ﾌｫｰﾏｯﾄ後の値
'*  備考　　　:
'*  更新履歴　: 2001/08/08 Ver 001 by 山村
'*  更新履歴　: 2001/10/04 Ver 001 "yyyy/mm","mm/dd" 追加　by 山村
'*  更新履歴　: 2001/12/12 Ver 003 "hh:nn:ss" 追加　by 宮城
'*  更新履歴　: 2002/01/11 Ver 004 ⑩～⑫ 追加　by 山村
'************************************************************************

	select case xFormat
	'①
	case "yyyy/mm/dd","YYYY/MM/DD"'日付をフォーマットして返す(yyyy/mm/dd)
		Format = Datepart("yyyy",xValue) & "/" & right("0" & Datepart("m",xValue),2) & "/" & right("0" & Datepart("d",xValue),2)
	'②
	case "yyyy/mm","YYYY/MM"'日付をフォーマットして返す(yyyy/mm)
		Format = Datepart("yyyy",xValue) & "/" & right("0" & Datepart("m",xValue),2) 
	'③
	case "mm/dd","MM/DD"'日付をフォーマットして返す(yyyy/mm/dd)
		Format = right("0" & Datepart("m",xValue),2) & "/" & right("0" & Datepart("d",xValue),2)
	'④
	case "yyyymmdd","YYYYMMDD"'日付をフォーマットして返す(yyyy/mm/dd)
		Format = Datepart("yyyy",xValue) & right("0" & Datepart("m",xValue),2) & right("0" & Datepart("d",xValue),2)
	'⑤
	case "aaa","AAA"	'曜日を返す(土)
		Format = weekdayname(weekday(xValue),true)
	'⑥
	case "aaaa","AAAA"	'曜日を返す(土曜日)
		Format = weekdayname(weekday(xValue),false)
	'⑦
	case "hh:nn","HH:NN"
		Format = right("0" & DatePart("h",xValue),2) & ":" & right("0" & DatePart("n",xValue),2)
	'⑧
	case "hhnnss","HHNNSS"
		Format = right("0" & DatePart("h",xValue),2) & right("0" & DatePart("n",xValue),2) & right("0" & DatePart("s",xValue),2)
	'⑨
	case "hh:nn:ss","HH:NN:SS"
		Format = right("0" & DatePart("h",xValue),2) & ":" & right("0" & DatePart("n",xValue),2) & ":" & right("0" & DatePart("s",xValue),2)
	'⑩
	case "yyyy年mm月dd日","YYYY年MM月DD日"
		Format = Datepart("yyyy",xValue) & "年" & right("0" & Datepart("m",xValue),2) & "月" & right("0" & Datepart("d",xValue),2) & "日"
	'⑪
	case "yyyy年mm月dd日 hh時nn分","YYYY年MM月DD日 HH時NN分"
		Format = Datepart("yyyy",xValue) & "年" & right("0" & Datepart("m",xValue),2) & "月" & right("0" & Datepart("d",xValue),2) & "日" & _
				 " " & right("0" & DatePart("h",xValue),2) & "時" & right("0" & DatePart("n",xValue),2) & "分"
	'⑫
	case "yyyy年mm月dd日 hh時nn分ss秒","YYYY年MM月DD日 HH時NN分ss秒"
		Format = Datepart("yyyy",xValue) & "年" & right("0" & Datepart("m",xValue),2) & "月" & right("0" & Datepart("d",xValue),2) & "日" & _
				 " " & right("0" & DatePart("h",xValue),2) & "時" & right("0" & DatePart("n",xValue),2) & "分" & right("0" & DatePart("s",xValue),2) & "秒"
	'⑬
	case "hh時nn分","HH時NN分"
		Format = right("0" & DatePart("h",xValue),2) & "時" & right("0" & DatePart("n",xValue),2) & "分" 
	'⑭
	case "hh時nn分ss秒","HH時NN分ss秒"
		Format = right("0" & DatePart("h",xValue),2) & "時" & right("0" & DatePart("n",xValue),2) & "分" & right("0" & DatePart("s",xValue),2) & "秒"
	end select
end function
%>
