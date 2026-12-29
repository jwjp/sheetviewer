// Texts of the pages that exist only in the web version. Every entry has the same shape in both languages.

export const site = "https://jiwon.io/sheetviewer/";

/** Texts that every page shares. */
export const shared = {
  en: {
    can: "What you can do", know: "Good to know", more: "Other formats", home: "All formats",
    privacy: "Your browser opens the file itself. Nothing is uploaded, and no account is needed.",
    offline: "After the first visit the viewer also works without an internet connection. Install it from the browser menu to open it like an app.",
    windows: "Windows app", source: "Source code",
  },
  ko: {
    can: "할 수 있는 일", know: "알아 둘 점", more: "다른 형식", home: "모든 형식",
    privacy: "브라우저가 파일을 직접 엽니다. 파일을 서버로 올리지 않고, 가입도 필요 없습니다.",
    offline: "한 번 방문한 뒤에는 인터넷 없이도 쓸 수 있습니다. 브라우저 메뉴에서 설치하면 앱처럼 열 수 있습니다.",
    windows: "Windows 앱", source: "소스 코드",
  },
};

const LIMIT = {
  en: "Files up to 30 MB can be opened. Excel sheets show the first 100,000 rows and 1,024 columns.",
  ko: "30MB까지 열 수 있습니다. 엑셀 시트는 첫 100,000행과 1,024열을 보여 줍니다.",
};

/** The first page has an empty path. The others are the address of the page. */
export const pages = [
  {
    path: "",
    en: {
      title: "Sheetview: open CSV, Excel and HanCell files in your browser",
      description: "A free, open-source viewer for XLSX, XLS, XLSB, ODS, CSV and HanCell (.cell) spreadsheets. Files are opened on your device and never uploaded.",
      intro: "Sheetview opens spreadsheets for reading, without Excel or HanCell.",
      can: ["Switch sheets, search all of them, and filter rows", "See stored formulas and calculate them again", "Open files protected with a password, if you know it", "Copy cells, export a sheet as CSV, and print"],
      know: ["Files are never changed. This is a viewer, not an editor.", LIMIT.en, "Macros never run."],
    },
    ko: {
      title: "시트뷰(Sheetview): CSV, 엑셀, 한셀 파일 뷰어",
      description: "XLSX, XLS, XLSB, ODS, CSV, 한셀(.cell) 파일을 설치 없이 여는 무료 오픈소스 뷰어입니다. 파일은 기기 안에서만 열리고 업로드되지 않습니다.",
      intro: "엑셀이나 한셀이 없어도 스프레드시트를 브라우저에서 바로 읽을 수 있습니다.",
      can: ["시트 전환, 모든 시트에서 찾기, 행 걸러 보기", "저장된 수식을 보고 다시 계산하기", "암호를 알면 암호가 걸린 파일도 열기", "셀 복사, CSV로 내보내기, 인쇄"],
      know: ["보기 전용이라 파일을 고치지 않습니다.", LIMIT.ko, "매크로는 실행하지 않습니다."],
    },
  },
  {
    path: "xlsx", name: "XLSX", badge: ".xlsx",
    en: {
      title: "XLSX viewer: open Excel files online | Sheetview",
      description: "Open XLSX, XLSM and XLSB files in your browser without Excel. Formatting, charts, notes and formulas are shown, and nothing is uploaded.",
      heading: "Open Excel files (XLSX)",
      intro: "Read an Excel workbook on a computer without Excel, and without sending it to an online service.",
      can: ["Open XLSX, XLSM and XLSB files", "See number formats, colors, borders, merged cells and conditional formatting", "Show stored formulas, and calculate them again from the saved values", "Look at pictures, notes, links, and the values of charts", "Open files protected with a password, if you know it"],
      know: ["Macros never run, and links to other files are not followed.", "A formula that cannot be calculated with certainty shows the value Excel saved.", LIMIT.en],
    },
    ko: {
      title: "XLSX 뷰어: 엑셀 파일 온라인으로 열기 | 시트뷰",
      description: "엑셀 없이 브라우저에서 XLSX, XLSM, XLSB 파일을 엽니다. 서식, 차트, 메모, 수식을 보여 주고 파일은 업로드하지 않습니다.",
      heading: "엑셀 파일(XLSX) 열기",
      intro: "엑셀이 없는 컴퓨터에서도, 온라인 서비스에 파일을 올리지 않고도 통합 문서를 읽을 수 있습니다.",
      can: ["XLSX, XLSM, XLSB 파일 열기", "숫자 형식, 색, 테두리, 병합, 조건부 서식 보기", "저장된 수식을 보고, 저장된 값으로 다시 계산하기", "그림, 메모, 링크, 차트의 값 보기", "암호를 알면 암호가 걸린 파일도 열기"],
      know: ["매크로를 실행하지 않고 다른 파일로 이어진 연결을 따라가지 않습니다.", "확실하게 계산할 수 없는 수식은 엑셀이 저장한 값을 보여 줍니다.", LIMIT.ko],
    },
  },
  {
    path: "xls", name: "XLS", badge: ".xls",
    en: {
      title: "XLS viewer: open old Excel files online | Sheetview",
      description: "Open XLS workbooks from Excel 97 to 2003 in your browser, including files with a password. Free, open source, and nothing is uploaded.",
      heading: "Open old Excel files (XLS)",
      intro: "XLS is the format Excel used until 2003. Old records and exports from business systems still use it.",
      can: ["Read values and formulas, and calculate them again", "See fonts, colors, borders, conditional formatting, notes, hidden rows and frozen panes", "Look at pictures, text boxes and charts", "Open files protected with a password, if you know it, also with the older methods", "Search all sheets, copy cells, and export a sheet as CSV"],
      know: ["Shapes without text are not shown, and charts are drawn in a simple form.", LIMIT.en],
    },
    ko: {
      title: "XLS 뷰어: 구형 엑셀 파일 온라인으로 열기 | 시트뷰",
      description: "엑셀 97~2003의 XLS 파일을 브라우저에서 엽니다. 암호가 걸린 파일도 열 수 있고, 무료 오픈소스이며 업로드하지 않습니다.",
      heading: "구형 엑셀 파일(XLS) 열기",
      intro: "XLS는 엑셀 2003까지 쓰던 형식입니다. 예전 자료나 업무 시스템에서 내려받은 파일에 아직 많이 쓰입니다.",
      can: ["값과 수식을 읽고 다시 계산하기", "글꼴, 색, 테두리, 조건부 서식, 메모, 숨긴 행, 틀 고정 보기", "그림, 글상자, 차트 보기", "암호를 알면 예전 방식으로 보호한 파일도 열기", "모든 시트에서 찾기, 셀 복사, CSV로 내보내기"],
      know: ["글자가 없는 도형은 표시하지 않고, 차트는 단순한 모양으로 그립니다.", LIMIT.ko],
    },
  },
  {
    path: "csv", name: "CSV", badge: ".csv",
    en: {
      title: "CSV viewer: open large CSV files online | Sheetview",
      description: "Open CSV and TSV files with up to a million rows in your browser. Choose the encoding and delimiter, search, and filter. Nothing is uploaded.",
      heading: "Open CSV files",
      intro: "Look through a CSV file as a table, without a spreadsheet program changing dates, long numbers or leading zeros.",
      can: ["Open CSV, TSV and TXT files with up to 1,000,000 rows", "Fix broken letters by choosing the encoding, such as UTF-8, EUC-KR, Shift_JIS or GB18030", "Choose the delimiter: comma, tab, semicolon or pipe", "Search, filter rows, and see the sum and average of selected numbers"],
      know: ["Values are shown exactly as the file stores them.", "Files up to 30 MB can be opened."],
    },
    ko: {
      title: "CSV 뷰어: 큰 CSV 파일 온라인으로 열기 | 시트뷰",
      description: "100만 행까지 CSV와 TSV 파일을 브라우저에서 엽니다. 깨진 한글은 인코딩을 골라 바로잡고, 찾기와 필터를 쓸 수 있습니다. 업로드하지 않습니다.",
      heading: "CSV 파일 열기",
      intro: "엑셀로 열면 날짜, 긴 숫자, 앞자리 0이 바뀌기도 합니다. 여기서는 CSV 파일을 저장된 그대로 표로 볼 수 있습니다.",
      can: ["CSV, TSV, TXT 파일을 1,000,000행까지 열기", "UTF-8, EUC-KR 등 인코딩을 골라 깨진 한글 바로잡기", "쉼표, 탭, 세미콜론, 세로줄 중에서 구분자 고르기", "찾기, 행 걸러 보기, 선택한 숫자의 합계와 평균 보기"],
      know: ["값은 파일에 저장된 그대로 보여 줍니다.", "30MB까지 열 수 있습니다."],
    },
  },
  {
    path: "ods", name: "ODS", badge: ".ods",
    en: {
      title: "ODS viewer: open OpenDocument spreadsheets online | Sheetview",
      description: "Read ODS spreadsheets from LibreOffice and OpenOffice in your browser, including files with a password. Nothing is uploaded.",
      heading: "Open OpenDocument spreadsheets (ODS)",
      intro: "ODS is the spreadsheet format of LibreOffice and OpenOffice. You can read it here without installing either of them.",
      can: ["Read values and formulas, and calculate them again", "See fonts, colors, borders, conditional formatting, notes, hidden rows and frozen panes", "Look at pictures, text boxes and charts", "Open files protected with a password, if you know it", "Search all sheets, copy cells, and export a sheet as CSV"],
      know: ["Shapes without text are not shown, and charts are drawn in a simple form.", LIMIT.en],
    },
    ko: {
      title: "ODS 뷰어: OpenDocument 스프레드시트 온라인으로 열기 | 시트뷰",
      description: "LibreOffice와 OpenOffice로 만든 ODS 파일을 브라우저에서 읽습니다. 암호가 걸린 파일도 열 수 있고 업로드하지 않습니다.",
      heading: "OpenDocument 스프레드시트(ODS) 열기",
      intro: "ODS는 LibreOffice와 OpenOffice의 스프레드시트 형식입니다. 두 프로그램을 설치하지 않아도 읽을 수 있습니다.",
      can: ["값과 수식을 읽고 다시 계산하기", "글꼴, 색, 테두리, 조건부 서식, 메모, 숨긴 행, 틀 고정 보기", "그림, 글상자, 차트 보기", "암호를 알면 암호가 걸린 파일도 열기", "모든 시트에서 찾기, 셀 복사, CSV로 내보내기"],
      know: ["글자가 없는 도형은 표시하지 않고, 차트는 단순한 모양으로 그립니다.", LIMIT.ko],
    },
  },
  {
    path: "cell", name: "CELL", badge: ".cell",
    en: {
      title: "CELL viewer: open HanCell files online | Sheetview",
      description: "Open Korean HanCell (.cell) spreadsheets in your browser without Hancom Office. Free, open source, and nothing is uploaded.",
      heading: "Open HanCell files (.cell)",
      intro: "CELL is the spreadsheet format of Hancom Office, used by Korean schools, companies and government offices. You can read these files on any system.",
      can: ["Read values and formulas, and calculate them again", "See solid fills, pictures, and the text of drawings", "Search all sheets, copy cells, and export a sheet as CSV"],
      know: ["Formatting and the place of drawings are simplified. When the exact look matters, check the file in HanCell.", "HanCell files with a password open only when they are protected in the way of Office.", LIMIT.en],
    },
    ko: {
      title: "한셀 뷰어: 한셀 파일(.cell) 온라인으로 열기 | 시트뷰",
      description: "한컴오피스 없이 브라우저에서 한셀(.cell) 파일을 엽니다. 무료 오픈소스이며 파일은 기기 밖으로 나가지 않습니다.",
      heading: "한셀 파일(.cell) 열기",
      intro: "한컴오피스를 설치하지 않아도 공공기관, 학교, 회사에서 받은 한셀 파일을 바로 읽을 수 있습니다. Windows가 아닌 기기에서도 브라우저만 있으면 됩니다.",
      can: ["값과 수식을 읽고 다시 계산하기", "단색 배경, 그림, 도형 안의 글자 보기", "모든 시트에서 찾기, 셀 복사, CSV로 내보내기"],
      know: ["서식과 도형 위치는 단순하게 표시합니다. 정확한 모양이 중요하면 한셀에서 확인하세요.", "암호가 걸린 한셀 파일은 Office와 같은 방식으로 보호한 경우에만 열립니다.", LIMIT.ko],
    },
  },
];
