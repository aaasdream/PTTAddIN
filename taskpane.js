Office.onReady((info) => {
    if (info.host === Office.HostType.PowerPoint) {
        document.getElementById("insertBtn").onclick = insertSvg;
    }
});

function insertSvg() {
    // 1. 取得你在文字框貼上的 SVG 程式碼
    let svgContent = document.getElementById("svgInput").value;

    // 如果是空的，就不執行
    if (!svgContent) {
        console.error("請先貼上 SVG 程式碼");
        return;
    }

    // 2. 將 SVG 字串轉換為 Base64 編碼
    // 注意：這裡使用 unescape 和 encodeURIComponent 是為了處理中文字元 (不然中文註解會報錯)
    let base64 = btoa(unescape(encodeURIComponent(svgContent)));
    
    // 3. 加上 data URI 前綴
    let base64Img = "data:image/svg+xml;base64," + base64;

    // 4. 呼叫 PowerPoint API 插入圖片
    Office.context.document.setSelectedDataAsync(
        base64Img,
        {
            coercionType: Office.CoercionType.Image, // 告訴 PPT 這是一張圖
            imageLeft: 50,  // 預設插入位置 (可選)
            imageTop: 50,
            imageWidth: 400 // 預設寬度 (可選)
        },
        function (asyncResult) {
            if (asyncResult.status === Office.AsyncResultStatus.Failed) {
                console.error("插入失敗: " + asyncResult.error.message);
            } else {
                console.log("大象插入成功！");
            }
        }
    );
}