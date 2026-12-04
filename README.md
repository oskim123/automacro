# 작업일지 정리

사진 속 종이 작업일지를 OCR로 읽고, 작업 내용을 검토·수정한 뒤 엑셀로 내려받는 앱입니다. Streamlit Cloud에서 실행할 수 있도록 `app.py`는 Streamlit 웹 앱입니다. 기존 Windows 데스크톱 앱은 `desktop_app.py`에 보존되어 있습니다.

## Streamlit Cloud 배포

1. Streamlit Community Cloud에서 이 GitHub 저장소를 연결합니다.
2. Branch는 `main`, Main file path는 `app.py`로 지정합니다.
3. 저장소가 업데이트되면 앱이 다시 배포됩니다. `requirements.txt`에서 Python 패키지를, `packages.txt`에서 Tesseract와 한국어 OCR 데이터를 설치합니다.

**개인정보 안내:** Streamlit Cloud에서 사진을 업로드하면 사진이 클라우드 서버로 전송되어 OCR 처리됩니다. 민감한 작업일지는 업로드하지 마세요. PC 안에서만 처리하려면 아래 로컬 실행 방법을 사용하세요.

## Streamlit 로컬 실행

Windows에서 PowerShell을 열고 프로젝트 폴더에서 실행합니다.

```powershell
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

브라우저가 열리면 작업일지 사진을 선택하고 `사진에서 글자 인식`을 누릅니다. 인식 결과는 비어 있는 작업 내용 입력란에 자동으로 복사됩니다. 날짜, 작업자, 작업 시간, 진행률, 특이사항은 확인하여 직접 입력합니다. 작업별로 한 행을 만들려면 작업 내용을 확인·정리한 뒤 각 작업마다 일지를 추가하세요. `엑셀로 저장`을 누르면 `.xlsx` 파일을 내려받습니다.

사진 OCR을 사용하려면 PC에도 Tesseract OCR과 한국어 데이터(`kor.traineddata`)를 설치해야 합니다. 작은 글씨나 표는 원본 해상도로 정면에서 촬영하면 더 잘 인식됩니다. OCR 결과는 사진 품질과 글씨체에 따라 달라질 수 있으므로 저장 전에 확인해 주세요.

공사일보 표 양식은 격자선을 감지해 기본 정보, 금일·명일 작업 보고, 투입 현황을 각각 나누어 인식합니다. 상단이 유지된 부분 스캔도 감지합니다. 이 방식은 표 전체를 한 번에 읽을 때보다 열과 행이 섞이는 현상을 줄이지만, 작은 글씨의 오인식까지 없애지는 못합니다. 해당 양식으로 감지되지 않는 문서는 전체 페이지 방식으로 인식합니다.

## Windows 데스크톱 앱 실행

Tkinter 기반 데스크톱 앱을 사용하려면 의존성을 설치한 뒤 실행합니다.

```powershell
python desktop_app.py
```

데스크톱 앱의 사진 인식에도 Windows용 Tesseract OCR과 한국어 언어 데이터가 필요합니다.
