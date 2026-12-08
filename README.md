# XLAutoMAIL - 엑셀 오토메일

Excel에서 수신자 목록과 메일 양식을 관리하고, Outlook으로 수신자별 메일을 작성·발송하는 VBA 도구입니다. 같은 안내문을 여러 사람에게 보내면서 이름, 금액, 이미지, 첨부파일 등을 각각 다르게 넣는 업무에 사용할 수 있습니다.

## v1.1 다운로드

**[XLAutoMAIL_V1.1.zip 다운로드](https://github.com/hauovv/XLAutoMAIL/raw/refs/heads/main/files/XLAutoMAIL_V1.1.zip)** · 약 1.19MB

Excel 파일과 샘플 첨부파일·이미지를 함께 묶은 패키지입니다. ZIP 전체를 압축 해제한 후 사용하세요.

```text
XLAutoMAIL_V1.1/
├─ XLAutoMAIL_V1.1.xlsm
├─ Attachment/
│  ├─ 1번수신자.pdf
│  ├─ 2번수신자.pdf
│  ├─ 3번수신자.pdf
│  ├─ 4번수신자.pdf
│  └─ 5번수신자.pdf
└─ Image/
   ├─ Logo.jpg
   └─ YETS_flow.jpg
```

[이전 버전 v1.0.1 다운로드](https://github.com/hauovv/XLAutoMAIL/raw/refs/heads/main/files/XLAutoMAIL_V1.0.1.zip)

## 사용 환경

- Windows용 데스크톱 Excel과 **클래식 Outlook**이 필요합니다.
- Outlook에 발송할 메일 계정이 설정되어 있어야 하며, Excel에서 이 파일의 매크로 실행을 허용해야 합니다.
- 새 Outlook과 웹용 Excel은 이 VBA·Outlook 자동화 방식의 실행 환경이 아닙니다. [Microsoft의 새 Outlook VBA 지원 안내](https://learn.microsoft.com/en-us/microsoft-365-apps/outlook/get-started/vba-alternatives)

## 처음 사용하는 순서

1. ZIP을 압축 해제하고 Excel 파일 옆에 `Attachment`, `Image` 폴더를 그대로 둡니다.
2. `XLAutoMAIL_V1.1.xlsm`을 열고 매크로를 허용합니다.
3. **Resources Update**를 눌러 현재 폴더의 첨부파일·이미지 목록을 불러옵니다.
4. `mList`의 수신자 주소와 발송 여부를 확인하고, `mResources`의 새 전체 경로를 복사해 이미지 열 `AC:AV`와 첨부파일 열 `AW:BP`의 해당 칸에 붙여넣습니다. **Resources Update만으로 mList의 기존 경로가 자동 변경되지는 않습니다.**
5. `mContents`에서 제목과 본문을 작성합니다. 표가 필요하면 `mTables`에서 범위를 지정하고 본문에 표 토큰을 넣습니다.
6. **Contents Update → Preview Current** 순서로 내용을 확인한 후 발송합니다.

샘플의 발송 여부에는 `YES`가 들어 있습니다. 처음에는 테스트할 수신자 한 명만 `YES`로 두고, 받는 사람·금액·첨부파일을 확인하세요. 동봉한 PDF와 이미지는 사용 예시용이며 실제 업무 자료로 교체해서 사용합니다.

## 주요 기능

| 기능 | 내용 |
|---|---|
| 수신자별 메일 구성 | 제목·본문의 `{4}` 같은 값을 mList 데이터로 치환 |
| 이미지·첨부파일 | 본문 이미지와 수신자별 첨부파일 연결 |
| Excel 표 삽입 | mTables의 셀 범위를 `{Table01}` 같은 토큰으로 본문에 삽입 |
| 본문 서식 | 글꼴·크기·색상·HTML 서식 설정 |
| Outlook 연동 | 서명, 읽음·배달 확인, 예약 발송 설정 |
| 발송 방식 | 대상자 미리보기, 개별 발송, 전체 또는 현재 번호부터 발송 |

## v1.1 변경 사항

- **본문 표 삽입:** 셀 범위의 내용과 서식을 HTML 표로 반영하고, 표 안의 수신자별 값도 치환합니다.
- **글꼴 선택:** 본문 글꼴을 Excel 셀의 드롭다운으로 선택하도록 변경했습니다.
- **첨부파일 확인:** 첨부파일을 찾을 수 없으면 해당 메일을 건너뛰거나 작업을 중단할 수 있습니다.
- **발송 대상·시간 확인:** 필터 등으로 숨긴 수신자 행은 발송 대상에서 제외하고, 예약 시간이 잘못되었거나 과거이면 발송을 중단합니다.
- **메일 구성 보완:** Outlook 서명의 HTML 유지와 수신자별 미리보기 처리를 보완했습니다.

## 프로그램 사용법

아래 기본 사용법의 화면 이미지는 v1.0.1 기준입니다. v1.1의 표 삽입 기능은 별도 항목에서 설명합니다.

### 1) 매크로 기능 사용

※ 주의: 파일이 열릴 때 다음과 같은 오류가 표시되면 다음 순서대로 조치하면 됩니다.

![macro01](pics/macro01.jpg)<br>
파일이 열릴 때 제한된 보기라고 나오면  <편집사용> 버튼을 클릭합니다.

![macro02](pics/macro02.jpg)<br>
매크로 사용과 관련된 보안경고가 나오면 <콘텐츠 사용>을 누릅니다.

![macro03](pics/macro03.jpg)<br>
만약, 매크로 사용 버튼이 표시되지 않거나 다음과 같은 경고가 표시되면

![macro04](pics/macro04.jpg)<br>
파일 속성(마우스로 파일선택→마우스 우클릭→메뉴에서 속성 선택)에서 "차단 해제"를 해 주어야 합니다.

<br>

### 2) mContents(메일내용) 시트 입력
![mContents01](pics/mContents01.jpg)<br>
Mail Option 에서는 메일의 설정을 변경할 수 있습니다.

- Request a Delivery Request : "YES"를 선택하면 메일이 성공적으로 배송되었을 때, 배송 완료 안내 메일이 수신됩니다.
- Request a Read Receipt : "YES"를 선택하면, 수신자가 메일을 읽었는지에 대한 확인 메일을 받을 수 있습니다.  
단, 수신자가 메일을 열 때 표시되는 '읽음 확인 메일을 보낼까요?'라는 팝업에서 *"예"를 선택한 경우에만 확인 메일이 발송됩니다.
- Use Signature : "YES"를 선택하면 Outlook에 설정한 서명을 사용합니다.(단, 서명기능을 사용하려면 *반드시 Outlook을 먼저 실행해야 합니다.)
- Use HTML : 메일 본문에 다양한 스타일을 적용하거나 이미지를 첨부하기 위해 필요한 옵션입니다. 반드시 "YES"로 설정하세요.
- Mail body font size and type : 메일 본문 전체에 적용할 폰트 크기를 설정할 수 있습니다.
- Delaty Delivery Do not delivery before : 배달 원하는 시간을 "2021-05-06 23:30"의 형태로 입력할 수 있습니다.(예약발송기능)  
보내는 메일마다 배달지연시간을 달리하려면 mList시트에 시간을 입력하고 여기에는 대체할 번호를 입력한다( 예: {8} )
- Send on Behalf of Another Person : 대리 발신 주소를 지정합니다. 해당 계정의 대리 발신 권한이 필요합니다.
 
<br>
 
![mContents02](pics/mContents02.jpg)<br>
Mail Body Table 에서는 메일 내용을 입력할 수 있습니다.

- Subject : 메일 제목을 입력하는 칸입니다.
- Body## : 메일 본문을 줄단위로 입력할 수 있습니다.
- Font Size : Font Size 항목에 값을 입력하면, 해당 줄에 입력한 글꼴 크기가 적용됩니다.(미 입력시 기본 폰트사이즈 적용)
- Color1 & Color 2 : 해당 칸에 적용할 색상을 셀 채우기로 지정한 후, 본문에서 색상을 적용하고 싶은 부분을 &lt;C1&gt;...&lt;/C1&gt; 형식으로 감싸면 해당 색상이 적용됩니다.
- Contents : 메일 본문을 입력하는 칸입니다. HTML을 사용하여 다양한 스타일을 적용할 수 있습니다.

**※ 항목 중 수신자별로 변경이 필요한 부분은 {4}와 같은 형식으로 작성하면, 해당 값은 mList에 입력된 내용으로 자동 대체됩니다.**  
**※ XLAutoMAIL 파일의 Styling code와 기본 입력된 샘플 컨텐츠를 참고해 주세요.**

<br>

![mContents03](pics/mContents03.jpg)<br>
메일 내용의 작성 및 수정이 완료된 후 반드시 **Contents Update** 버튼을 눌러야 합니다.

<br>

![mContents04](pics/mContents04.jpg)<br>
Preview Sample 버튼을 통해 메일의 Sample을 프리뷰 할 수 있습니다.

<br>

### 3) mResources(첨부파일) 시트 입력
![mResources01](pics/mResources01.jpg)<br>
Resources Update 버튼을 누르면 mResources 시트에 파일리스트가 업데이트 됩니다.

![mResources02](pics/mResources02.jpg)
- Attachment 폴더와 Image Folder에 넣은 파일의 이름과 파일경로가 표시됩니다.
- 메일 본문에 넣을 이미지와 첨부파일의 현재 경로를 mList의 해당 열에 입력합니다.
- **Resources Update는 mResources의 목록만 갱신합니다. mList에 남아 있는 이전 PC의 경로는 갱신된 경로로 직접 바꿔 주세요.**  

<br>

### 4) mList(발송리스트) 시트 입력
mList 시트에서는 메일 수신자와 수신자 별로 변경이 필요한 내용, 첨부이미지, 첨부파일 등을 입력할 수 있습니다.

![mList01](pics/mList01.jpg)
- No. : 수신자번호
- Whether to send (YES or NO) : 메일 자동발송 여부 YES or NO
- Recipient Mail (TO) {1} : 수신자 메일주소
- Carbon Copy (CC) {2} : CC 메일주소
- Blind Carbon Copy (BCC) {3} : BCC 메일주소
- Value to replace {4} - {25} : 대체할 내용
<br>

![mList02](pics/mList02.jpg)
 - image {26} - {45} : 메일본문에 첨부할 이미지파일 주소
<br>

![mList03](pics/mList03.jpg)
 - File name of Attachment 1 - 20 : 메일에 첨부할 파일 주소
<br>

### 5) mTables(본문 표) 설정

Excel 셀 범위를 메일 본문의 HTML 표로 넣을 수 있습니다. 이미지로 변환하지 않고 표의 문자와 셀 구조를 본문에 반영합니다.

1. `mTables`의 4행부터 A열 **Table Code**, B열 **Range**, C열 **Font**, D열 **Size**를 설정합니다. 예: A4에 `{Table01}`, B4에 `=TableRange(F5:J8)`. 범위는 셀 주소로 직접 지정하거나 다른 시트를 참조할 수도 있습니다.
2. `mContents`의 본문에 `{Table01}`처럼 해당 표의 토큰을 넣습니다.
3. **Contents Update**를 실행한 뒤 **Preview Current**로 메일에서 표를 확인합니다.

- 병합 셀, 배경색, 글자색, 테두리, 정렬, 열 너비와 표시된 숫자 형식을 반영합니다.
- 숨긴 행과 열은 표에서 제외합니다.
- Font와 Size를 비우면 본문 설정을 따릅니다. Size에 `Excel`을 입력하면 셀별 글자 크기를 유지합니다.
- 표 안의 `{4}` 같은 수신자별 값도 `mList`의 값으로 바뀝니다.

Outlook에서 표시하는 HTML 표이므로 최종 줄바꿈과 너비는 미리보기에서 확인해 주세요.

### 6) XLAutoMAIL 메일보내기

![mSend01](pics/mSend01.jpg)

각 시트에 모든 내용 입력이 완료되었으면 XLAutoMAIL 리본메뉴를 통해 Outlook으로 메일을 자동으로 발송합니다.
메일 컨텐츠 작성이 완료되었다면 **Contents Update**를 눌러야 Outlook에 적용됩니다.

#### Mail Send 메뉴
대상자 전체에게 자동메일 보내기
- Send Mail ALL : mList에 보내기로 체크한(YES) 모든 사람에게 메일을 발송합니다.
- Send Mail from Current Number : mList에 보내기로 체크한(YES) 사람 중 현재 수신자 번호부터 끝까지 메일을 발송합니다.

#### 1 by 1 메뉴
대상자 한사람씩 메일내용을 리뷰하고 개별발송하기

![mSend02](pics/mSend02.jpg)<br>
mContents시트에서 스핀버튼을 통해 현재 대상자 번호를 변경할 수 있습니다.
중요 메일은 대상자별로 내용을 리뷰한 후 개별 발송할 수 있습니다.

- 현재 수신자 번호 이전 대상자의 메일을 미리보기합니다.
- 현재 수신자 번호 대상자의 메일을 미리보기합니다.
- 현재 수신자 번호 다음 대상자의 메일을 미리보기합니다.

## 프로그램 사용 예시

![mSend03](pics/mSend03.jpg)<br>
📌 기본 파일에는 샘플 메일 예제가 포함되어 있습니다.  
먼저 **Resources Update** 버튼으로 첨부파일 경로를 갱신한 후, **Preview Current** 버튼을 눌러 샘플 메일을 확인해보세요.


![mSend04](pics/mSend04.jpg)<br>
**Preview Current** 실행 시 아웃룩 화면
