// ==========================================
// 1. GLOBAL EVENT TRIGGERS
// ==========================================
function onEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  const row = e.range.getRow();
  const col = e.range.getColumn();

  if (sheet.getName() === "Task Details" && row >= 5) {
    if (col === 3) {
      handleTaskEdit(e);
    }
    if (col === 4) {
      handleSortAndSync();
    }
  }

  if (sheet.getName() === "Checklist" && row >= 6 && col === 2) {
    handleChecklistToggle(e);
  }
}

// ==========================================
// 2. CHECKLIST INTERACTION LOGIC
// ==========================================
function handleChecklistToggle(e) {
  const clSheet = e.range.getSheet();
  const clRow = e.range.getRow();
  const isChecked = (e.range.getValue() === true || e.range.getValue() === "TRUE");

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tdSheet = ss.getSheetByName("Task Details");
  const tdRow = clRow - 1; 

  const cleanText = tdSheet.getRange("C" + tdRow).getValue();
  const isReq = (tdSheet.getRange("D" + tdRow).getValue() === true || tdSheet.getRange("D" + tdRow).getValue() === "TRUE");

  if (cleanText === "") return; 

  const targetTextCell = clSheet.getRange("C" + clRow);

  if (isReq && !isChecked) {
    targetTextCell.setValue(cleanText + " ❗").setFontWeight("bold").setFontColor("#B30000");
  } else {
    targetTextCell.setValue(cleanText).setFontWeight("normal").setFontColor("#000000");
  }
}

// ==========================================
// 3. TASK SYNCHRONIZATION LOGIC
// ==========================================
function handleTaskEdit(e) {
  const sheet = e.range.getSheet();
  const startRow = e.range.getRow();
  const numRows = e.range.getNumRows(); 
  const taskValues = e.range.getValues(); 
  
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const checklistSheet = ss.getSheetByName("Checklist");
  
  for (let i = 0; i < numRows; i++) {
    const taskText = taskValues[i][0];
    const currentRow = startRow + i;
    const checklistRow = currentRow + 1;
    
    const targetCheckbox = checklistSheet.getRange("B" + checklistRow);
    const targetText = checklistSheet.getRange("C" + checklistRow);
    
    const dateCell = sheet.getRange("B" + currentRow);
    const reqCell = sheet.getRange("D" + currentRow); 
    
    if (taskText === "") {
      targetText.clearContent();
      targetText.setFontWeight("normal").setFontColor("#000000");
      targetCheckbox.clearDataValidations(); 
      targetCheckbox.clearContent();
      
      dateCell.clearContent();
      reqCell.clearDataValidations();
      reqCell.clearContent();
      
    } else {
      targetCheckbox.insertCheckboxes();

      if (reqCell.isBlank()) {
        reqCell.insertCheckboxes();
        reqCell.setValue(false); 
      }

      const isReq = (reqCell.getValue() === true || reqCell.getValue() === "TRUE");
      const isDone = (targetCheckbox.getValue() === true || targetCheckbox.getValue() === "TRUE");

      if (isReq && !isDone) {
        targetText.setValue(taskText + " ❗").setFontWeight("bold").setFontColor("#B30000");
      } else {
        targetText.setValue(taskText).setFontWeight("normal").setFontColor("#000000");
      }

      if (dateCell.isBlank()) {
        dateCell.setValue(new Date()).setNumberFormat("d-mmm-yyyy");
      }
      
      if (checklistRow > 30) {
        const formatSource = checklistSheet.getRange("B" + (checklistRow - 1) + ":E" + (checklistRow - 1));
        const targetRowRange = checklistSheet.getRange("B" + checklistRow + ":E" + checklistRow);
        formatSource.copyTo(targetRowRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      }
    }
  }
}

// ==========================================
// 4. SORTING AND DATA INTEGRITY
// ==========================================
function handleSortAndSync() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tdSheet = ss.getSheetByName("Task Details");
  const clSheet = ss.getSheetByName("Checklist");
  
  const tdLastRow = tdSheet.getLastRow();
  if (tdLastRow < 5) return; 
  
  const numTasks = tdLastRow - 4; 

  const tdData = tdSheet.getRange(5, 2, numTasks, 3).getValues();
  const clData = clSheet.getRange(6, 2, numTasks, 2).getValues();
  
  let reqTasks = [];
  let normalTasks = [];
  
  for (let i = 0; i < numTasks; i++) {
    if (tdData[i][1] !== "") {
      const taskObj = {
        date: tdData[i][0],
        task: tdData[i][1],
        required: tdData[i][2] === true || tdData[i][2] === "TRUE",
        doneStatus: clData[i][0]
      };
      
      if (taskObj.required) {
        reqTasks.push(taskObj);
      } else {
        normalTasks.push(taskObj);
      }
    }
  }
  
  reqTasks.sort((a, b) => a.task.toString().localeCompare(b.task.toString()));

  const sortedTasks = reqTasks.concat(normalTasks);
  
  let newTdData = [];
  let newClData = [];
  let fontWeights = [];
  let fontColors = [];
  
  for (let i = 0; i < sortedTasks.length; i++) {
    newTdData.push([sortedTasks[i].date, sortedTasks[i].task, sortedTasks[i].required]);
    
    const isDone = (sortedTasks[i].doneStatus === true || sortedTasks[i].doneStatus === "TRUE");

    if (sortedTasks[i].required && !isDone) {
      newClData.push([sortedTasks[i].doneStatus, sortedTasks[i].task + " ❗"]);
      fontWeights.push(["bold"]);
      fontColors.push(["#B30000"]); 
    } else {
      newClData.push([sortedTasks[i].doneStatus, sortedTasks[i].task]);
      fontWeights.push(["normal"]);
      fontColors.push(["#000000"]);
    }
  }

  if (sortedTasks.length > 0) {
    tdSheet.getRange(5, 2, sortedTasks.length, 3).setValues(newTdData);
    clSheet.getRange(6, 2, sortedTasks.length, 2).setValues(newClData);
    
    const clTaskRange = clSheet.getRange(6, 3, sortedTasks.length, 1);
    clTaskRange.setFontWeights(fontWeights);
    clTaskRange.setFontColors(fontColors);
  }
  
  const leftoverRows = numTasks - sortedTasks.length;
  if (leftoverRows > 0) {
    const tdClearRange = tdSheet.getRange(5 + sortedTasks.length, 2, leftoverRows, 3);
    tdClearRange.clearContent();
    tdClearRange.clearDataValidations();
    
    const clClearRange = clSheet.getRange(6 + sortedTasks.length, 2, leftoverRows, 2);
    clClearRange.clearContent();
    clClearRange.clearDataValidations();
    
    const clClearFormatRange = clSheet.getRange(6 + sortedTasks.length, 3, leftoverRows, 1);
    clClearFormatRange.setFontWeight("normal").setFontColor("#000000");
  }
}

// ==========================================
// 5. SHIFT SUMMARY AND ARCHIVING
// ==========================================
function refreshAndSummarizeShift() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tdSheet = ss.getSheetByName("Task Details");
  const clSheet = ss.getSheetByName("Checklist");
  const sumSheet = ss.getSheetByName("Shift Summary"); 

  if (!sumSheet) {
    SpreadsheetApp.getUi().alert("Please create a sheet named 'Shift Summary' first!");
    return;
  }

  const now = new Date();
  const hour = now.getHours();
  let currentShift = (hour >= 6 && hour < 18) ? 1 : 2;
  const dateString = Utilities.formatDate(now, ss.getSpreadsheetTimeZone(), "dd-MMM-yyyy");
  const shiftLabel = "Shift " + currentShift + " (" + dateString + ")";

  const tdLastRow = Math.max(tdSheet.getLastRow(), 5);
  const numTasks = tdLastRow - 4; 
  if (numTasks <= 0) return;

  const tdData = tdSheet.getRange(5, 2, numTasks, 3).getValues();
  const clData = clSheet.getRange(6, 2, numTasks, 2).getValues();

  let summaryTasks = [];
  let tasksToUncheck = [];

  for (let i = 0; i < numTasks; i++) {
    const taskText = tdData[i][1];
    if (taskText === "") continue;

    const isRequired = (tdData[i][2] === true || tdData[i][2] === "TRUE");
    const isDone = (clData[i][0] === true || clData[i][0] === "TRUE");

    summaryTasks.push([taskText, isDone]);

    if (!isRequired && isDone) {
      tasksToUncheck.push(i + 6); 
    }
  }

  sumSheet.getRange("B4").setValue("Shift").setFontWeight("bold").setBackground("#e2e6d5");
  sumSheet.getRange("C4").setValue("TASK").setFontWeight("bold").setBackground("#e2e6d5");
  sumSheet.getRange("D4").setValue("Completed?").setFontWeight("bold").setBackground("#e2e6d5");

  if (currentShift === 1) {
    const lastRowSum = Math.max(sumSheet.getLastRow(), 5);
    sumSheet.getRange(5, 1, lastRowSum, 5).clearContent().clearDataValidations();

    sumSheet.getRange("B5").setValue(shiftLabel).setFontWeight("bold");

    if (summaryTasks.length > 0) {
      const taskRange = sumSheet.getRange(6, 3, summaryTasks.length, 1);
      const checkRange = sumSheet.getRange(6, 4, summaryTasks.length, 1);
      
      const taskNames = summaryTasks.map(t => [t[0]]);
      const checkValues = summaryTasks.map(t => [t[1]]);
      
      taskRange.setValues(taskNames);
      checkRange.insertCheckboxes().setValues(checkValues);
    }
    const nextRow = 6 + summaryTasks.length;
    sumSheet.getRange("B" + nextRow).setValue("Shift 2").setFontWeight("bold");
    
  } else {
    const sumData = sumSheet.getRange("B5:B" + Math.max(sumSheet.getLastRow(), 5)).getValues();
    let shift2StartRow = -1;
    for (let i = 0; i < sumData.length; i++) {
      if (sumData[i][0].toString().includes("Shift 2")) {
        shift2StartRow = i + 5;
        break;
      }
    }
    
    if (shift2StartRow === -1) {
      shift2StartRow = Math.max(sumSheet.getLastRow() + 2, 5); 
    }

    const lastRowSum = Math.max(sumSheet.getLastRow(), shift2StartRow);
    const rowsToClear = lastRowSum - shift2StartRow + 1;
    if (rowsToClear > 0) {
      sumSheet.getRange(shift2StartRow, 1, rowsToClear, 5).clearContent().clearDataValidations();
    }

    sumSheet.getRange("B" + shift2StartRow).setValue(shiftLabel).setFontWeight("bold");

    if (summaryTasks.length > 0) {
      const taskRange = sumSheet.getRange(shift2StartRow + 1, 3, summaryTasks.length, 1);
      const checkRange = sumSheet.getRange(shift2StartRow + 1, 4, summaryTasks.length, 1);
      
      const taskNames = summaryTasks.map(t => [t[0]]);
      const checkValues = summaryTasks.map(t => [t[1]]);
      
      taskRange.setValues(taskNames);
      checkRange.insertCheckboxes().setValues(checkValues);
    }
  }

  tasksToUncheck.forEach(rowNum => {
    clSheet.getRange("B" + rowNum).setValue(false);
    
    const tdRow = rowNum - 1;
    const isReq = (tdSheet.getRange("D" + tdRow).getValue() === true || tdSheet.getRange("D" + tdRow).getValue() === "TRUE");
    if (isReq) {
      const cleanText = tdSheet.getRange("C" + tdRow).getValue();
      clSheet.getRange("C" + rowNum).setValue(cleanText + " ❗").setFontWeight("bold").setFontColor("#B30000");
    }
  });

  ss.toast("Shift " + currentShift + " summary logged perfectly!", "Refresh Complete", 3);
}
