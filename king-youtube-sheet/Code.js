// Constants
const SHEET_NAMES = {
  VIDEO_SEARCH: "검색 결과"
};

// Main function to open sidebar
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('YouTube 검색 분석')
    .addItem('분석 도구 열기', 'openSidebar')
    .addItem('목차 생성', 'createContentsSheet')
    .addSeparator()
    .addItem('API Key 받는 법', 'showApiKeyInstructions')
    .addItem('킹왕짱유튜브시트 활용하는 법', 'showTemplateUsage')
    .addItem('스스로 유튜브시트 만드는 법', 'showTemplateInstructions')
    .addToUi();
}



function createContentsSheet() {
  var spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = spreadsheet.getSheets();
  var contentsSheet = spreadsheet.getSheetByName("목차");

  // "목차" 시트가 없으면 새로 만듭니다.
  if (!contentsSheet) {
    contentsSheet = spreadsheet.insertSheet("목차", 0); // 목차 시트를 맨 앞에 생성
  }

  // "목차" 시트를 초기화합니다.
  contentsSheet.clear();
  contentsSheet.appendRow(["링크"]); // 헤더 행 추가

  // 모든 시트의 하이퍼링크를 "목차" 시트에 추가합니다.
  sheets.forEach(function(sheet) {
    var sheetName = sheet.getName();
    var url = spreadsheet.getUrl() + "#gid=" + sheet.getSheetId();
    var hyperlinkFormula = '=HYPERLINK("' + url + '", "' + sheetName + '")';
    contentsSheet.appendRow([hyperlinkFormula]);
  });

  // "목차" 시트를 자동으로 조정합니다.
  contentsSheet.setColumnWidth(1, 200);
}

function openSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('YouTube 검색 분석')
    .setWidth(300);
  SpreadsheetApp.getUi().showSidebar(html);
}

// API Key management
function setupAPIKeys(apiKeys) {
  PropertiesService.getScriptProperties().setProperty('API_KEYS', JSON.stringify(apiKeys));
  Logger.log('API Keys have been set');
}

function getAPIKeys() {
  const apiKeys = PropertiesService.getScriptProperties().getProperty('API_KEYS');
  return apiKeys ? JSON.parse(apiKeys) : [];
}

function getApiKeyManagementHtml() {
  return HtmlService.createHtmlOutputFromFile('ApiKeyManagement').getContent();
}

// Main search function
// Code.gs 파일에서
function searchYouTubeVideos(query, maxResults, searchType, apiKey) {
  try {
    Logger.log('Starting YouTube search for query: ' + query);
    const videos = getYouTubeVideos(query, maxResults, searchType, apiKey);
    const newSheet = createNewSheet(query);
    if (!newSheet || !sheetExists(newSheet)) {
      throw new Error('새 시트를 생성할 수 없거나 시트가 존재하지 않습니다.');
    }
    displayVideoResults(newSheet, videos, searchType);
    Logger.log('YouTube search completed successfully for: ' + query);
    return { 
      success: true, 
      query: query,
      resultCount: videos.length  // 검색 결과 수 추가
    };
  } catch (error) {
    logError('searchYouTubeVideos', error);
    return { 
      success: false, 
      error: error.message 
    };
  }
}

function getYouTubeVideos(query, maxResults, searchType, apiKey) {
  let allVideos = [];
  let nextPageToken = '';

  while (allVideos.length < maxResults) {
    const searchUrl = `https://www.googleapis.com/youtube/v3/search?part=snippet&q=${encodeURIComponent(query)}&type=video&maxResults=50&key=${apiKey}&pageToken=${nextPageToken}`;
    const searchResponse = UrlFetchApp.fetch(searchUrl, {muteHttpExceptions: true});
    const searchData = JSON.parse(searchResponse.getContentText());
    
    if (searchData.error) {
      throw new Error(`YouTube API 오류: ${searchData.error.message}`);
    }
    
    if (!searchData.items || searchData.items.length === 0) {
      break; // 더 이상 결과가 없으면 루프 종료
    }
    
    const videoIds = searchData.items.map(item => item.id.videoId).join(',');
    const videosUrl = `https://www.googleapis.com/youtube/v3/videos?part=snippet,statistics${searchType !== 'basic' ? ',contentDetails' : ''}&id=${videoIds}&key=${apiKey}`;
    const videosResponse = UrlFetchApp.fetch(videosUrl, {muteHttpExceptions: true});
    const videosData = JSON.parse(videosResponse.getContentText());

    if (videosData.error) {
      throw new Error(`YouTube API 오류: ${videosData.error.message}`);
    }

    const videos = videosData.items.map(item => ({
      videoId: item.id,
      title: item.snippet.title,
      channelTitle: item.snippet.channelTitle,
      channelId: item.snippet.channelId,
      thumbnailUrl: item.snippet.thumbnails.high.url,
      publishedAt: item.snippet.publishedAt,
      viewCount: parseInt(item.statistics.viewCount || '0'),
      likeCount: parseInt(item.statistics.likeCount || '0'),
      commentCount: parseInt(item.statistics.commentCount || '0'),
      duration: searchType !== 'basic' ? item.contentDetails.duration : '',
      description: searchType !== 'basic' ? item.snippet.description : '',
      tags: searchType === 'complete' ? (item.snippet.tags || []).join(', ') : ''
    }));

    allVideos = allVideos.concat(videos);

    if (!searchData.nextPageToken || allVideos.length >= maxResults) {
      break;
    }
    nextPageToken = searchData.nextPageToken;
  }

  allVideos = allVideos.slice(0, maxResults); // 요청한 수만큼만 잘라냄

  if (searchType === 'complete') {
    const channelIds = [...new Set(allVideos.map(video => video.channelId))];
    const chunkedChannelIds = chunkArray(channelIds, 50);
    
    let allChannelData = [];
    chunkedChannelIds.forEach(chunk => {
      const channelsUrl = `https://www.googleapis.com/youtube/v3/channels?part=statistics&id=${chunk.join(',')}&key=${apiKey}`;
      const channelsResponse = UrlFetchApp.fetch(channelsUrl, {muteHttpExceptions: true});
      const channelsData = JSON.parse(channelsResponse.getContentText());
      
      if (channelsData.error) {
        console.error(`채널 데이터 가져오기 오류: ${channelsData.error.message}`);
      } else if (channelsData.items) {
        allChannelData = allChannelData.concat(channelsData.items);
      }
    });

    const channelSubscribers = {};
    allChannelData.forEach(channel => {
      channelSubscribers[channel.id] = channel.statistics.subscriberCount;
    });

    allVideos.forEach(video => {
      video.subscriberCount = parseInt(channelSubscribers[video.channelId] || '0');
    });
  }

  return allVideos;
}

// chunkArray 함수는 이전과 동일

// 배열을 지정된 크기의 청크로 나누는 헬퍼 함수
function chunkArray(array, chunkSize) {
  const chunks = [];
  for (let i = 0; i < array.length; i += chunkSize) {
    chunks.push(array.slice(i, i + chunkSize));
  }
  return chunks;
}

// Sheet creation and display functions
function createNewSheet(query) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  let newSheet;
  let insertIndex = 0;

  const RESERVED_SHEETS = ["목차", "사용법"];
  
  // 현재 시트 상태 로깅
  Logger.log('현재 시트 목록:');
  sheets.forEach((sheet, index) => {
    Logger.log(`${index}: ${sheet.getName()}`);
  });

  const reservedSheetIndices = sheets
    .map((sheet, index) => ({ 
      name: sheet.getName(), 
      index: index 
    }))
    .filter(sheet => RESERVED_SHEETS.includes(sheet.name));

  // 발견된 예약 시트 로깅
  Logger.log('발견된 예약 시트:');
  reservedSheetIndices.forEach(sheet => {
    Logger.log(`${sheet.name}: 인덱스 ${sheet.index}`);
  });

  if (reservedSheetIndices.length > 0) {
    insertIndex = Math.max(...reservedSheetIndices.map(sheet => sheet.index)) + 1;
  }

  Logger.log(`새 시트 생성 위치: ${insertIndex}`);

  try {
    newSheet = ss.insertSheet(query, insertIndex);
    Logger.log(`새 시트 생성 완료: ${query}`);
  } catch (error) {
    let counter = 1;
    while (true) {
      try {
        const newName = query + ' (' + counter + ')';
        newSheet = ss.insertSheet(newName, insertIndex);
        Logger.log(`새 시트 생성 완료 (번호 추가): ${newName}`);
        break;
      } catch (e) {
        counter++;
      }
    }
  }
  return newSheet;
}
function displayVideoResults(sheet, videos, searchType) {
  const headers = ["썸네일", "동영상 ID", "제목", "채널명", "업로드 날짜"];
  if (searchType === 'complete') {
    headers.push(
      "구독자 수",
      "조회수",
      "좋아요 수",
      "댓글 수",
      "구독자대비 조회수 비율",
      "조회수대비 좋아요 비율",
      "영상 길이",
      "설명",
      "태그"
    );
  } else if (searchType !== 'basic') {
    headers.push("조회수", "좋아요 수", "댓글 수", "영상 길이", "설명");
  } else {
    headers.push("조회수", "좋아요 수", "댓글 수");
  }
  
  // 헤더 설정
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setValues([headers])
             .setBackground("#f3f3f3")
             .setFontWeight("bold")
             .setVerticalAlignment("top");

  const data = videos.map(video => {
    const date = new Date(video.publishedAt);
    const formattedDate = Utilities.formatDate(date, "GMT+9", "yyyy-MM-dd");
    // 썸네일에 하이퍼링크 적용
    const thumbnailFormula = `=HYPERLINK("https://www.youtube.com/watch?v=${video.videoId}", IMAGE("${video.thumbnailUrl}"))`;
    
    let row = [
      thumbnailFormula,
      video.videoId,
      video.title,
      video.channelTitle,
      // new Date(video.publishedAt).toLocaleString()
      formattedDate  // 수정된 날짜 형식

    ];

    if (searchType === 'complete') {
      const viewToSubRatio = video.subscriberCount > 0 
        ? Math.round((video.viewCount / video.subscriberCount) * 100)
        : 0;
      
      const likeToViewRatio = video.viewCount > 0 
        ? Math.round((video.likeCount / video.viewCount) * 100)
        : 0;

      row.push(
        video.subscriberCount,
        video.viewCount,
        video.likeCount,
        video.commentCount,
        `${viewToSubRatio}%`,
        `${likeToViewRatio}%`,
        formatDuration(video.duration),
        video.description,
        video.tags
      );
    } else if (searchType !== 'basic') {
      row.push(
        video.viewCount,
        video.likeCount,
        video.commentCount,
        formatDuration(video.duration),
        video.description
      );
    } else {
      row.push(
        video.viewCount,
        video.likeCount,
        video.commentCount
      );
    }
    return row;
  });

  // 데이터 범위 설정 및 스타일 적용
  const dataRange = sheet.getRange(2, 1, data.length, data[0].length);
  dataRange.setValues(data)
           .setVerticalAlignment("top")
           .setWrap(true);

  // 열 너비 설정
  sheet.setColumnWidth(1, 200);  // 썸네일
  sheet.setColumnWidth(2, 100);  // 동영상 ID
  sheet.setColumnWidth(3, 300);  // 제목
  sheet.setColumnWidth(4, 150);  // 채널명
  sheet.setColumnWidth(5, 150);  // 업로드 날짜

  if (searchType === 'complete') {
    sheet.setColumnWidth(6, 100);   // 구독자 수
    sheet.setColumnWidth(7, 100);   // 조회수
    sheet.setColumnWidth(8, 100);   // 좋아요 수
    sheet.setColumnWidth(9, 100);   // 댓글 수
    sheet.setColumnWidth(10, 100);  // 구독자대비 조회수 비율
    sheet.setColumnWidth(11, 100);  // 조회수대비 좋아요 비율
    sheet.setColumnWidth(12, 100);  // 영상 길이
    sheet.setColumnWidth(13, 300);  // 설명
    sheet.setColumnWidth(14, 200);  // 태그
  } else if (searchType !== 'basic') {
    sheet.setColumnWidths(6, 3, 100);  // 조회수, 좋아요 수, 댓글 수
    sheet.setColumnWidth(9, 100);      // 영상 길이
    sheet.setColumnWidth(10, 300);     // 설명
  } else {
    sheet.setColumnWidths(6, 3, 100);  // 조회수, 좋아요 수, 댓글 수
  }

  // 행 높이 설정
  sheet.setRowHeights(2, sheet.getLastRow() - 1, 151);

  // 필터 추가
  sheet.getDataRange().createFilter();
  const dateColumn = 5;
  const dateRange = sheet.getRange(2, dateColumn, sheet.getLastRow() - 1, 1);
  dateRange.setNumberFormat('yyyy-mm-dd');

}

// Utility functions
function formatDuration(duration) {
  // duration이 없거나 유효하지 않은 경우 처리
  if (!duration) {
    return "00:00";  // 혹은 "-" 등 원하는 기본값
  }

  // PT로 시작하지 않는 경우 처리
  if (!duration.startsWith('PT')) {
    return "00:00";
  }

  try {
    const match = duration.match(/PT(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?/);
    
    // 매치되는 값이 없는 경우 처리
    if (!match) {
      return "00:00";
    }

    const hours = parseInt(match[1] || '0');
    const minutes = parseInt(match[2] || '0');
    const seconds = parseInt(match[3] || '0');
    
    if (hours > 0) {
      return `${hours}:${minutes.toString().padStart(2, '0')}:${seconds.toString().padStart(2, '0')}`;
    } else {
      return `${minutes}:${seconds.toString().padStart(2, '0')}`;
    }
  } catch (error) {
    Logger.log(`Duration 포맷 오류: ${error.message}, 입력값: ${duration}`);
    return "00:00";  // 에러 발생 시 기본값 반환
  }
}
// 사용자별 설정을 저장하는 함수
function setUserProperty(key, value) {
  PropertiesService.getUserProperties().setProperty(key, value);
}

// 사용자별 설정을 가져오는 함수
function getUserProperty(key) {
  return PropertiesService.getUserProperties().getProperty(key) === 'true';
}

// 상수에 버전 정보 추가
const APP_INFO = {
  VERSION: "2.0",
  LAST_UPDATED: "2024.11.24"
};
function logError(functionName, error) {
  Logger.log(`Error in ${functionName}: ${error.message}`);
  Logger.log(`Stack trace: ${error.stack}`);
}

function sheetExists(sheet) {
  try {
    var _ = sheet.getRange('A1');
    return true;
  } catch (e) {
    return false;
  }
}
function getApiKeyManagementHtml() {
  return `
    <!DOCTYPE html>
    <html>
    <head>
      <base target="_top">
      <style>
        body { font-family: Arial, sans-serif; padding: 20px; }
        input { width: 100%; margin-bottom: 10px; padding: 5px; }
        button { background-color: #4CAF50; color: white; padding: 10px; border: none; cursor: pointer; }
      </style>
    </head>
    <body>
      <h2>API 키 관리</h2>
      <div id="apiKeyInputs"></div>
      <button onclick="saveApiKeys()">저장</button>
      <script>
        function loadApiKeys() {
          google.script.run.withSuccessHandler(function(keys) {
            const container = document.getElementById('apiKeyInputs');
            keys.forEach((key, index) => {
              const input = document.createElement('input');
              input.type = 'text';
              input.value = key || '';
              input.placeholder = 'API 키 ' + (index + 1);
              container.appendChild(input);
            });
          }).getAPIKeys();
        }
        function saveApiKeys() {
          const inputs = document.querySelectorAll('input');
          const keys = Array.from(inputs).map(input => input.value);
          google.script.run.withSuccessHandler(function() {
            alert('API 키가 저장되었습니다.');
            google.script.host.close();
          }).setupAPIKeys(keys);
        }
        loadApiKeys();
      </script>
    </body>
    </html>
  `;
}

function showApiKeyManagementDialog() {
  var html = HtmlService.createHtmlOutputFromFile('ApiKeyManagement')
      .setWidth(400)
      .setHeight(400);  // 높이를 400픽셀로 증가
  SpreadsheetApp.getUi().showModalDialog(html, 'API 키 관리');
}
function updateSidebarApiKeys() {
  var sidebar = HtmlService.createHtmlOutputFromFile('Sidebar')
      .setTitle('YouTube 검색 분석')
      .setWidth(300);
  SpreadsheetApp.getUi().showSidebar(sidebar);
}
function showUserGuide() {
  var html = HtmlService.createHtmlOutputFromFile('UserGuide')
      .setWidth(600)
      .setHeight(400);
  SpreadsheetApp.getUi().showModalDialog(html, 'YouTube 검색 분석 도구 사용법');
}

function showApiKeyInstructions() {
  var htmlOutput = HtmlService
    .createHtmlOutput('<p>👇 영상보고 따라하기 </p>' +
                      '<iframe width="250" height="140" src="https://www.youtube.com/embed/PFVpKloJvEI?si=bnJ7tS4N9LId7EkM" frameborder="0" allowfullscreen></iframe>'+ '<ol>' +
                      '<li>크롬에 "YouTube Data API v3"를 검색해서 들어갑니다.</li>' +
                      '<li>약관에 동의합니다.</li>' +
                      '<li>"프로젝트 만들기"를 클릭합니다.</li>' +
                      '<li>"만들기"를 클릭합니다.</li>' +
                      '<li>YouTube Data API v3 화면에서 "사용"을 클릭합니다.</li>' +
                      '<li>"사용자 인증 정보"를 클릭합니다.</li>' +
                      '<li>"사용자 인증 정보 만들기"를 클릭합니다.</li>' +
                      '<li>API 키를 복사해서 보관합니다.</li>' +
                      '<li>시트의 메뉴에서 "YouTube 검색","API 키 설정"을 차례로 누른 뒤 붙여넣습니다.</li>' +
                      '</ol>')
    .setTitle('유튜브 API Key 받는 방법')
    .setWidth(300)
    .setHeight(400);
  SpreadsheetApp.getUi().showSidebar(htmlOutput);
}
function showTemplateUsage() {
  var htmlOutput = HtmlService
    .createHtmlOutput('<p>👇 영상보고 따라하기</p>' +
                      '<iframe width="250" height="140" src="https://www.youtube.com/embed/1LWExgCvLj8" frameborder="0" allowfullscreen></iframe>' +
                      '<div style="text-align: center;">' +
                      '<p>데이터 기반으로</p>' +
                      '<p>썸네일, 제목, 설명, 태그 만드는 법</p>' +
                      '</br>'+
                      '<p>고퀄리티 무료특강</p>' + 
                      '<p>AI유튜브학교에</p>'+
                      '<p>참여하세요!</p>' +
                      '<br>' +
                      '<br>' +




                      '<a href="https://www.youtube.com/@%EC%A1%B0%ED%98%84%EC%A0%95%EC%9D%98AI%EC%8B%A4%ED%97%98%EC%8B%A4" target="_blank">' +
                          '<button style="font-size: 14px; padding: 10px 20px; color: #9C27B0; background-color: #F3E5F5; border: none; border-radius: 9999px; cursor: pointer;">[조현정의AI실험실] 바로가기</button>' +
                          '</a>' +
                      '</div>')                      
    .setTitle('유튜브영상수집 시트 사용 방법')
    .setWidth(300)
    .setHeight(400);
  SpreadsheetApp.getUi().showSidebar(htmlOutput);
}

function showTemplateInstructions() {
  var htmlOutput = HtmlService
    .createHtmlOutput('<p>👇 영상보고 따라하기</p>' +
                      '<iframe width="250" height="140" src="https://www.youtube.com/embed/C1cSuv_V0M8" frameborder="0" allowfullscreen></iframe>' +
                      '<div style="text-align: center;">' +
                      '<p>이제는</p>' +
                      '<p>코딩 하나도 모르는 우리도</p>' +
                      '<p>반복되는 업무를</p>'+
                      '<p>자동화시킬 수 있어요</p>' +
                      '</br>'+
                      '<p>[조현정의AI실험실]에서</p>'+
                      '<p>쉽고 재미있는</p>' + 
                      '<p>AI자동화를 배워보세요!</p>' +
                       '<br>' +
                      '<a href="https://www.youtube.com/@%EC%A1%B0%ED%98%84%EC%A0%95%EC%9D%98AI%EC%8B%A4%ED%97%98%EC%8B%A4" target="_blank">' +
                          '<button style="font-size: 14px; padding: 10px 20px; color: #9C27B0; background-color: #F3E5F5; border: none; border-radius: 9999px; cursor: pointer;">[조현정의AI실험실] 바로가기</button>' +
                          '</a>' +
                      '</div>')
    .setTitle('AI로 자동화 템플릿 만드는 법')
    .setWidth(300) 
    .setHeight(400);  
  SpreadsheetApp.getUi().showSidebar(htmlOutput);
}