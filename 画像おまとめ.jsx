(function () {
  if (app.documents.length === 0) {
    alert("ドキュメントを開いてから実行してな！");
    return;
  }

  var doc = app.activeDocument;
  var docPath = doc.fullName.parent;
  var links = doc.placedItems;

  if (links.length === 0) {
    alert("リンクされてる画像が見つからへんかったで！");
    return;
  }

  var processedCount = 0;
  var skippedCount = 0;

  for (var i = 0; i < links.length; i++) {
    var item = links[i];

    // fileプロパティがない＝埋め込み画像はスキップ
    if (typeof item.file === "undefined" || item.file === null) {
      continue;
    }

    var sourceFile = new File(item.file);
    var destFile = new File(docPath + "/" + sourceFile.name);

    if (!destFile.exists) {
      try {
        sourceFile.copy(destFile);
        processedCount++;
      } catch (e) {
        alert("コピー失敗：" + sourceFile.name + "\n" + e.message);
        continue;
      }
    } else {
      skippedCount++;
    }

    try {
      item.file = destFile;
    } catch (e) {
      alert("再リンク失敗：" + destFile.name + "\n" + e.message);
    }
  }

  alert(
    "コピー＆再リンク完了！\n" +
    "コピーした画像：" + processedCount + " 件\n" +
    "すでに存在してたからスキップ：" + skippedCount + " 件"
  );
})();
