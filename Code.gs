function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Custom Scripts')
      .addItem('Calculate Curve Score', 'calculateCurvedAPScores')
      .addItem('Calculate No-Curve Score', 'caclulateRegularAPScore')
      .addItem('Email Address', 'generateEmailAddress')
      .addItem('Generate Comment & Highlight Grade', 'generateSchoologyCommentAndHighlight')
      .addToUi();
}

function generateSchoologyCommentAndHighlight() {
  // Prompts user to submit sheet information
  const mcCol = Browser.inputBox('Enter column with MCQ score: ', 'Column Letter', Browser.Buttons.OK_CANCEL);
  const frqCol = Browser.inputBox('Enter column with FRQ score: ', 'Column Letter', Browser.Buttons.OK_CANCEL);
  const compositeCol = Browser.inputBox('Enter column with composite score: ', 'Column Letter', Browser.Buttons.OK_CANCEL);
  const noCurveCol = Browser.inputBox('Enter column with No Curve score: ', 'Column Letter', Browser.Buttons.OK_CANCEL);
  const curveCol = Browser.inputBox('Enter column with Curve score: ', 'Column Letter', Browser.Buttons.OK_CANCEL);
  const start = Browser.inputBox('Enter row of first student:', 'Start Row', Browser.Buttons.OK_CANCEL);
  const end = Browser.inputBox('Enter row of last value:', 'End Row', Browser.Buttons.OK_CANCEL);
  const outputCol = Browser.inputBox('Enter column to output comment: ', 'Column Letter', Browser.Buttons.OK_CANCEL);
  
  // Check if user canceled
  if (mcCol === 'cancel' || frqCol === 'cancel' || compositeCol === 'cancel' || 
      noCurveCol === 'cancel' || curveCol === 'cancel' || start === 'cancel' || 
      end === 'cancel' || outputCol === 'cancel') {
    Logger.log('User canceled the operation');
    return;
  }

  // Get the Google Sheet object
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  // Convert start and end to numbers
  const startRow = parseInt(start);
  const endRow = parseInt(end);
  
  // Get all the data we need for each student row
  const mcqRange = sheet.getRange(mcCol + startRow + ":" + mcCol + endRow);
  const frqRange = sheet.getRange(frqCol + startRow + ":" + frqCol + endRow);
  const compositeRange = sheet.getRange(compositeCol + startRow + ":" + compositeCol + endRow);
  const noCurveRange = sheet.getRange(noCurveCol + startRow + ":" + noCurveCol + endRow);
  const curveRange = sheet.getRange(curveCol + startRow + ":" + curveCol + endRow);
  const outputRange = sheet.getRange(outputCol + startRow + ":" + outputCol + endRow);
  
  // Get the values from each range
  const mcqValues = mcqRange.getValues();
  const frqValues = frqRange.getValues();
  const compositeValues = compositeRange.getValues();
  const noCurveValues = noCurveRange.getValues();
  const curveValues = curveRange.getValues();
  
  // Define colors
  const paleYellow = '#fffacd';  // Pale yellow for higher score
  const lightGrey = '#d3d3d3';   // Light grey for '-' values and absent comments
  const white = '#ffffff';       // White to clear formatting
  
  // Prepare array to hold all comments
  const comments = [];
  
  // Loop through each student row
  for (let i = 0; i < mcqValues.length; i++) {
    const mcqScore = mcqValues[i][0];
    const frqScore = frqValues[i][0];
    const compositeScore = compositeValues[i][0];
    const noCurveScore = noCurveValues[i][0];
    const curveScore = curveValues[i][0];
    const currentRow = startRow + i;
    
    // Get individual cells for formatting
    const noCurveCell = sheet.getRange(noCurveCol + currentRow);
    const curveCell = sheet.getRange(curveCol + currentRow);
    const outputCell = sheet.getRange(outputCol + currentRow);
    
    // Reset grade cells to white first
    noCurveCell.setBackground(white);
    curveCell.setBackground(white);
    outputCell.setBackground(white);
    
    let comment;
    
    // Check if student was absent (composite score is '-')
    if (compositeScore === '-') {
      comment = "You were absent or did not finish taking the exam. Please schedule a time to take this exam.";
      outputCell.setBackground(lightGrey);
      
      // Also make grade cells grey if they contain '-'
      if (noCurveScore === '-') {
        noCurveCell.setBackground(lightGrey);
      }
      if (curveScore === '-') {
        curveCell.setBackground(lightGrey);
      }
    } else {
      // Student took the exam, generate normal comment
      
      // Determine which grading method was used
      const gradingMethod = noCurveScore > curveScore ? "no curve" : "curve";
      
      // Generate the comment
      comment = `Composite Score: ${compositeScore} (${mcqScore} + ${frqScore}). Grade based on ${gradingMethod}`;
      
      // Handle grade cell highlighting
      // Handle '-' values (make them grey)
      if (noCurveScore === '-') {
        noCurveCell.setBackground(lightGrey);
      }
      if (curveScore === '-') {
        curveCell.setBackground(lightGrey);
      }
      
      // If both values are not '-', compare them for highlighting
      if (noCurveScore !== '-' && curveScore !== '-') {
        const noCurveNum = parseFloat(noCurveScore);
        const curveNum = parseFloat(curveScore);
        
        if (noCurveNum > curveNum) {
          noCurveCell.setBackground(paleYellow);
        } else if (curveNum > noCurveNum) {
          curveCell.setBackground(paleYellow);
        }
        // If they're equal, both stay white (no highlighting)
      } else if (noCurveScore !== '-' && curveScore === '-') {
        // Only no curve score exists, highlight it
        noCurveCell.setBackground(paleYellow);
      } else if (curveScore !== '-' && noCurveScore === '-') {
        // Only curve score exists, highlight it
        curveCell.setBackground(paleYellow);
      }
    }
    
    // Add comment to array
    comments.push([comment]);
  }
  
  // Write all comments to the output column at once
  outputRange.setValues(comments);
  
  Logger.log('Comments generated and grades highlighted successfully for ' + comments.length + ' students');
}

function caclulateRegularAPScore() {
  // Prompts user to submit sheet information
  const inputCol = Browser.inputBox('Enter column with scores: ', 'Column Letter', Browser.Buttons.OK_CANCEL);
  const start = Browser.inputBox('Enter start range:', 'Start Row', Browser.Buttons.OK_CANCEL);
  const end = Browser.inputBox('Enter end value:', 'End Row', Browser.Buttons.OK_CANCEL);
  const outputCol = Browser.inputBox('Enter column to paste scores: ', 'Column Letter', Browser.Buttons.OK_CANCEL);
  
  // Check if user canceled
  if (inputCol === 'cancel' || start === 'cancel' || end === 'cancel' || outputCol === 'cancel') {
    Logger.log('User canceled the operation');
    return;
  }

  // Get the Google Sheet object, and select the values from the designated column
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const range = sheet.getRange(inputCol+start+":"+inputCol+end);
  const values = range.getValues();
  
  /**
   * Syllabus Grading Scale
   * 5 (A) --> 100% - 88%
   * 4 (B) --> 87% - 75%
   * 3 (C) --> 74% - 60%
   * 2 (D) --> 59% - 30%
   * 1 (F) --> 29% - 0%
   */
  const thresholds = [30, 60, 75, 88];
  
  // Calculate AP scores, preserving "-" for missing entries
  const apScores = values.map(row => {
    const score = row[0];
    if (score === "-" || typeof score !== "number" || isNaN(score)) return "-";
    if (score < thresholds[0]) return 1;
    if (score < thresholds[1]) return 2;
    if (score < thresholds[2]) return 3;
    if (score < thresholds[3]) return 4;
    return 5;
  });

  // Set the AP scores in the output column
  const apScoresRange = sheet.getRange(outputCol+start+":"+outputCol+end);
  apScoresRange.setValues(apScores.map(score => [score]));
}

function calculateCurvedAPScores() {
  // Prompts user to submit sheet information
  const inputCol = Browser.inputBox('Enter column with scores: ', 'Column Letter', Browser.Buttons.OK_CANCEL);
  const start = Browser.inputBox('Enter start range:', 'Start Row', Browser.Buttons.OK_CANCEL);
  const end = Browser.inputBox('Enter end value:', 'End Row', Browser.Buttons.OK_CANCEL);
  const outputCol = Browser.inputBox('Enter column to paste scores: ', 'Column Letter', Browser.Buttons.OK_CANCEL);
  
  // Check if user canceled
  if (inputCol === 'cancel' || start === 'cancel' || end === 'cancel' || outputCol === 'cancel') {
    Logger.log('User canceled the operation');
    return;
  }
  
  // Get the Google Sheet object, and select the values from the designated column
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const range = sheet.getRange(inputCol+start+":"+inputCol+end);
  const values = range.getValues();
  
  // Get scores and create array of objects with original index and score
  const scoreObjects = values.map((row, index) => ({
    index: index,
    score: row[0],
    isMissing: row[0] === "-" || typeof row[0] !== "number" || isNaN(row[0])
  }));
  
  // Get valid scores for calculation
  const validScoreObjects = scoreObjects.filter(obj => !obj.isMissing);
  
  // Sort valid scores in descending order
  validScoreObjects.sort((a, b) => b.score - a.score);
  
  const totalValidStudents = validScoreObjects.length;
  const cutoffs = {
    five: Math.floor(totalValidStudents * 0.1),    // top 10%
    four: Math.floor(totalValidStudents * 0.2),    // next 20%
    three: Math.floor(totalValidStudents * 0.6),   // next 30%
    two: Math.floor(totalValidStudents * 0.8)      // next 20%
  };
  
  // Create array with same length as original data
  const curvedScores = new Array(scoreObjects.length).fill("-");
  
  // Assign curved scores only to valid entries
  validScoreObjects.forEach((obj, position) => {
    if (position <= cutoffs.five) {
      curvedScores[obj.index] = 5;
    } else if (position <= cutoffs.four) {
      curvedScores[obj.index] = 4;
    } else if (position <= cutoffs.three) {
      curvedScores[obj.index] = 3;
    } else if (position <= cutoffs.two) {
      curvedScores[obj.index] = 2;
    } else {
      curvedScores[obj.index] = 1;
    }
  });
  
  // Set the AP scores in the output column
  const apScoresRange = sheet.getRange(outputCol+start+":"+outputCol+end);
  apScoresRange.setValues(curvedScores.map(score => [score]));
}

function generateEmailAddress() {
  // Get the active spreadsheet
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  // Prompt the user for the column letter and string to append
  var columnLetter = Browser.inputBox("Enter the column letter:");
  var stringToAppend = "@mymail.lausd.net";
  
  // Convert column letter to column number
  var columnNumber = columnLetter.toUpperCase().charCodeAt(0) - 64;
  
  // Get all values in the specified column
  var columnRange = sheet.getRange(1, columnNumber, sheet.getLastRow(), 1);
  var values = columnRange.getValues();
  
  // Append the string to each non-empty cell
  for (var i = 0; i < values.length; i++) {
    if (values[i][0] !== "") {
      values[i][0] += stringToAppend;
    }
  }
  
  // Set the modified values back to the sheet
  columnRange.setValues(values);
}
