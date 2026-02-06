// Database of 50 questions based on Chapter 4 (Spreadsheets)
const questions = [
    // --- 20 EASY (1 Mark each) ---
    {
        q: "What is the primary document used in Excel to store and manipulate data?",
        options: ["Workbook", "Worksheet", "Cell", "Column"],
        answer: 1,
        difficulty: "easy",
        explanation: "The worksheet is the primary document where data is stored."
    },
    {
        q: "How many columns are in a standard MS Excel worksheet (version 2016)?",
        options: ["256", "1024", "16,384", "65,536"],
        answer: 2,
        difficulty: "easy",
        explanation: "Modern Excel worksheets contain 16,384 columns (A to XFD)."
    },
    {
        q: "A group of worksheets stored in a single file is called a:",
        options: ["Table", "Folder", "Workbook", "Database"],
        answer: 2,
        difficulty: "easy",
        explanation: "A workbook is the Excel file that contains one or more worksheets."
    },
    {
        q: "True or False: Cell references are case sensitive (e.g., A1 is different from a1).",
        options: ["True", "False"],
        answer: 1,
        difficulty: "easy",
        explanation: "Excel is not case sensitive regarding cell references."
    },
    {
        q: "The intersection of a column and a row is called a:",
        options: ["Box", "Grid", "Cell", "Range"],
        answer: 2,
        difficulty: "easy",
        explanation: "Every box in the grid is a 'cell', identified by its column and row."
    },
    {
        q: "Which key moves the selection to the next cell to the right?",
        options: ["Enter", "Shift", "Tab", "Space"],
        answer: 2,
        difficulty: "easy",
        explanation: "The Tab key moves the cursor one cell to the right."
    },
    {
        q: "What is the shortcut to select all cells in a worksheet?",
        options: ["Ctrl + A", "Ctrl + Home", "Alt + Enter", "Ctrl + S"],
        answer: 0,
        difficulty: "easy",
        explanation: "Ctrl + A is the standard 'Select All' shortcut."
    },
    {
        q: "By default, numbers are displayed in which format in Excel?",
        options: ["Currency", "Accounting", "General", "Scientific"],
        answer: 2,
        difficulty: "easy",
        explanation: "The default format for any new cell is 'General'."
    },
    {
        q: "What is the shortcut to Undo the last action?",
        options: ["Ctrl + U", "Ctrl + Z", "Ctrl + Y", "Ctrl + X"],
        answer: 1,
        difficulty: "easy",
        explanation: "Ctrl + Z reverses the last command or entry."
    },
    {
        q: "True or False: Columns are identified by numbers (1, 2, 3...).",
        options: ["True", "False"],
        answer: 1,
        difficulty: "easy",
        explanation: "Columns are identified by letters (A, B, C), while rows use numbers."
    },
    {
        q: "Which mouse pointer shape indicates you can select a cell?",
        options: ["Thin black cross", "Thick white cross", "Double arrow", "Hand icon"],
        answer: 1,
        difficulty: "easy",
        explanation: "The thick white cross is the standard selection pointer."
    },
    {
        q: "To move to the A1 cell instantly, you should press:",
        options: ["Home", "Ctrl + Home", "Shift + Home", "Alt + Home"],
        answer: 1,
        difficulty: "easy",
        explanation: "Ctrl + Home always returns the cursor to the top-left cell (A1)."
    },
    {
        q: "True or False: You can rename a sheet by double-clicking its tab at the bottom.",
        options: ["True", "False"],
        answer: 0,
        difficulty: "easy",
        explanation: "Double-clicking the sheet tab allows for quick renaming."
    },
    {
        q: "Which of these is a valid cell reference?",
        options: ["1A", "A1", "A-1", "1-A"],
        answer: 1,
        difficulty: "easy",
        explanation: "References must start with the column letter followed by the row number."
    },
    {
        q: "What is the 'Formula Bar' used for?",
        options: ["Naming the file", "Entering or viewing data and formulas", "Changing the theme", "Deleting rows"],
        answer: 1,
        difficulty: "easy",
        explanation: "The Formula Bar shows the content of the active cell."
    },
    {
        q: "True or False: Every formula in Excel must begin with an equal sign (=).",
        options: ["True", "False"],
        answer: 0,
        difficulty: "easy",
        explanation: "The '=' sign tells Excel that the following characters constitute a formula."
    },
    {
        q: "To delete the contents of a cell, you can press the _______ key.",
        options: ["Delete", "Space", "Shift", "End"],
        answer: 0,
        difficulty: "easy",
        explanation: "The Delete key clears the data within the cell."
    },
    {
        q: "Which tab on the Ribbon contains the 'Font' and 'Alignment' groups?",
        options: ["Insert", "Page Layout", "Home", "Data"],
        answer: 2,
        difficulty: "easy",
        explanation: "The Home tab contains the most frequently used formatting tools."
    },
    {
        q: "True or False: A range is a group of two or more cells.",
        options: ["True", "False"],
        answer: 0,
        difficulty: "easy",
        explanation: "A range is any collection of selected cells (e.g., A1:B10)."
    },
    {
        q: "To add a new worksheet, you click the ____ button next to existing sheet tabs.",
        options: ["Minus (-)", "Plus (+)", "X", "Star"],
        answer: 1,
        difficulty: "easy",
        explanation: "The '+' icon adds a new blank worksheet to the workbook."
    },

    // --- 20 MEDIUM (2 Marks each) ---
    {
        q: "Which feature allows you to drag the corner of a cell to repeat data or continue a series?",
        options: ["AutoSum", "AutoFill", "AutoCorrect", "Flash Fill"],
        answer: 1,
        difficulty: "medium",
        explanation: "AutoFill uses the 'fill handle' to copy data or continue patterns."
    },
    {
        q: "How many rows are available in a modern Excel (2016) worksheet?",
        options: ["65,536", "1,048,576", "256", "16,384"],
        answer: 1,
        difficulty: "medium",
        explanation: "Modern Excel supports over 1 million rows."
    },
    {
        q: "Which function is used to add a range of numbers automatically?",
        options: ["AVERAGE", "COUNT", "SUM", "MAX"],
        answer: 2,
        difficulty: "medium",
        explanation: "SUM is the standard function for addition."
    },
    {
        q: "To keep the top row visible while scrolling down, you use:",
        options: ["Split Screen", "Freeze Panes", "Lock Cells", "Wrap Text"],
        answer: 1,
        difficulty: "medium",
        explanation: "Freeze Panes locks specific rows or columns in place."
    },
    {
        q: "What is the shortcut to display all formulas in the sheet?",
        options: ["Ctrl + F", "Ctrl + ~", "Ctrl + Shift + F", "Alt + F8"],
        answer: 1,
        difficulty: "medium",
        explanation: "Ctrl + ~ (grave accent) toggles between showing values and formulas."
    },
    {
        q: "If a cell shows '#######', what does it usually mean?",
        options: ["The formula is wrong", "The column is too narrow", "The cell is deleted", "The file is corrupted"],
        answer: 1,
        difficulty: "medium",
        explanation: "Excel shows hashes when a column isn't wide enough to display the number."
    },
    {
        q: "Which command combines multiple cells into one large cell?",
        options: ["Wrap Text", "Merge & Center", "Shrink to Fit", "Group"],
        answer: 1,
        difficulty: "medium",
        explanation: "Merge & Center creates one cell out of many and centers the text."
    },
    {
        q: "In Excel, 'Sorting' data means:",
        options: ["Deleting duplicates", "Arranging data in a specific order (A-Z or 1-10)", "Filtering out values", "Changing cell colors"],
        answer: 1,
        difficulty: "medium",
        explanation: "Sorting organizes data alphabetically or numerically."
    },
    {
        q: "Which operator is used for 'Power' or 'Exponentiation' in Excel?",
        options: ["*", "/", "^", "+"],
        answer: 2,
        difficulty: "medium",
        explanation: "The caret (^) is used for exponents (e.g., 2^3)."
    },
    {
        q: "True or False: You can hide an entire column so it doesn't appear on screen.",
        options: ["True", "False"],
        answer: 0,
        difficulty: "medium",
        explanation: "Right-clicking a column header and selecting 'Hide' removes it from view."
    },
    {
        q: "What is the result of =5+2*3 in Excel?",
        options: ["21", "11", "10", "13"],
        answer: 1,
        difficulty: "medium",
        explanation: "Excel follows PEMDAS: 2*3=6, then 5+6=11."
    },
    {
        q: "Which key is used to select non-adjacent cells?",
        options: ["Shift", "Alt", "Ctrl", "Space"],
        answer: 2,
        difficulty: "medium",
        explanation: "Hold Ctrl to click and select cells that aren't next to each other."
    },
    {
        q: "Which feature 'wraps' extra-long text into multiple lines within one cell?",
        options: ["Merge Cells", "Wrap Text", "AutoFit", "Orientation"],
        answer: 1,
        difficulty: "medium",
        explanation: "Wrap Text increases row height to show all text in one cell."
    },
    {
        q: "What happens if you double-click the boundary between two column headers?",
        options: ["The column is deleted", "The column AutoFits to the widest content", "The column hides", "A new column is inserted"],
        answer: 1,
        difficulty: "medium",
        explanation: "This is a shortcut to AutoFit the column width."
    },
    {
        q: "Which tab is used to insert Charts into a worksheet?",
        options: ["Home", "Insert", "Design", "Review"],
        answer: 1,
        difficulty: "medium",
        explanation: "The Insert tab contains all chart and illustration options."
    },
    {
        q: "True or False: The 'Orientation' button can rotate text diagonally or vertically.",
        options: ["True", "False"],
        answer: 0,
        difficulty: "medium",
        explanation: "Orientation allows you to change the angle of the text."
    },
    {
        q: "To 'Clear Formats' but keep the data, where do you go?",
        options: ["Delete key", "Home > Clear > Clear Formats", "Backspacing", "Cut and Paste"],
        answer: 1,
        difficulty: "medium",
        explanation: "The Clear menu allows you to remove formatting without losing the text."
    },
    {
        q: "Which function returns the largest value in a range?",
        options: ["MIN", "MAX", "LARGE", "HIGH"],
        answer: 1,
        difficulty: "medium",
        explanation: "MAX stands for Maximum value."
    },
    {
        q: "What is a 'Relative Cell Reference'?",
        options: ["A reference that never changes", "A reference that changes when a formula is copied", "A reference to another workbook", "A reference to a family member"],
        answer: 1,
        difficulty: "medium",
        explanation: "Relative references (like A1) adjust based on where you move the formula."
    },
    {
        q: "True or False: You can apply a 'Filter' to see only rows that meet certain criteria.",
        options: ["True", "False"],
        answer: 0,
        difficulty: "medium",
        explanation: "Filtering hides data that doesn't match your requirements."
    },

    // --- 10 HARD (3 Marks each) ---
    {
        q: "Which symbol is used to create an 'Absolute Cell Reference'?",
        options: ["%", "#", "$", "@"],
        answer: 2,
        difficulty: "hard",
        explanation: "The dollar sign ($A$1) locks the reference so it doesn't change when copied."
    },
    {
        q: "In the function =IF(A1>50, 'Pass', 'Fail'), what happens if A1 is 50?",
        options: ["Pass", "Fail", "Error", "Nothing"],
        answer: 1,
        difficulty: "hard",
        explanation: "Since 50 is not GREATER than 50, it triggers the 'False' value (Fail)."
    },
    {
        q: "Which feature is used to highlight cells with a red color if their value is less than 50?",
        options: ["Format Painter", "Conditional Formatting", "Cell Styles", "Data Validation"],
        answer: 1,
        difficulty: "hard",
        explanation: "Conditional Formatting changes appearance based on rules/values."
    },
    {
        q: "What is the primary difference between a 'Function' and a 'Formula'?",
        options: ["Functions are longer", "Functions are built-in pre-set formulas", "Formulas are only for math", "There is no difference"],
        answer: 1,
        difficulty: "hard",
        explanation: "A formula is any calculation; a function (like SUM) is a built-in shortcut."
    },
    {
        q: "What does the 'VLOOKUP' function do?",
        options: ["Views the spreadsheet layout", "Searches for a value in the first column of a table", "Verifies if a formula is correct", "Calculates the variance"],
        answer: 1,
        difficulty: "hard",
        explanation: "VLOOKUP stands for Vertical Lookup, used to find data in a list."
    },
    {
        q: "To select the 'Current Region' (all data surrounding the active cell), you press:",
        options: ["Ctrl + A", "Ctrl + Shift + 8", "Ctrl + Space", "Shift + Space"],
        answer: 1,
        difficulty: "hard",
        explanation: "Ctrl + Shift + 8 selects the connected block of data."
    },
    {
        q: "Which error code appears if you try to divide a number by zero?",
        options: ["#VALUE!", "#REF!", "#DIV/0!", "#NAME?"],
        answer: 2,
        difficulty: "hard",
        explanation: "#DIV/0! is the specific error for division by zero."
    },
    {
        q: "What is the purpose of 'Data Validation'?",
        options: ["To protect the file with a password", "To restrict the type of data or values users enter into a cell", "To check for spelling errors", "To speed up the computer"],
        answer: 1,
        difficulty: "hard",
        explanation: "Data Validation ensures users enter the 'right' kind of data (e.g., only numbers)."
    },
    {
        q: "If you want to reference 'Sheet2' in a formula on 'Sheet1', how is it written?",
        options: ["Sheet2!A1", "Sheet2@A1", "Sheet2:A1", "Sheet2-A1"],
        answer: 0,
        difficulty: "hard",
        explanation: "Excel uses the exclamation mark to separate sheet names from cell references."
    },
    {
        q: "What is a 'Pivot Table' used for?",
        options: ["To create 3D drawings", "To summarize, analyze, and explore large amounts of data", "To change the color of the entire workbook", "To insert videos into cells"],
        answer: 1,
        difficulty: "hard",
        explanation: "Pivot Tables are one of Excel's most powerful data analysis tools."
    }
];

let currentQuestion = 0;
let userAnswers = new Array(questions.length).fill(null);

function loadQuestion() {
    const q = questions[currentQuestion];
    const container = document.getElementById('question-body');
    const counter = document.getElementById('question-counter');
    
    counter.innerText = `السؤال ${currentQuestion + 1} من ${questions.length}`;
    
    let html = `
        <div class="diff-tag ${q.difficulty}">${q.difficulty.toUpperCase()}</div>
        <div class="question-text">${q.q}</div>
        <div class="options-container">
    `;
    
    q.options.forEach((opt, index) => {
        const isChecked = userAnswers[currentQuestion] === index ? 'checked' : '';
        html += `
            <label class="option-label">
                <input type="radio" name="q${currentQuestion}" value="${index}" ${isChecked} onchange="saveAnswer(${index})">
                <span>${opt}</span>
            </label>
        `;
    });
    
    html += `</div>`;
    container.innerHTML = html;

    document.getElementById('prev-btn').disabled = currentQuestion === 0;
    
    if (currentQuestion === questions.length - 1) {
        document.getElementById('next-btn').classList.add('hidden');
        document.getElementById('submit-btn').classList.remove('hidden');
    } else {
        document.getElementById('next-btn').classList.remove('hidden');
        document.getElementById('submit-btn').classList.add('hidden');
    }
}

function saveAnswer(index) {
    userAnswers[currentQuestion] = index;
}

function nextQuestion() {
    if (currentQuestion < questions.length - 1) {
        currentQuestion++;
        loadQuestion();
    }
}

function prevQuestion() {
    if (currentQuestion > 0) {
        currentQuestion--;
        loadQuestion();
    }
}

function submitExam() {
    let totalScore = 0;
    let maxPossibleScore = 0;

    questions.forEach((q, index) => {
        let weight = q.difficulty === 'easy' ? 1 : (q.difficulty === 'medium' ? 2 : 3);
        maxPossibleScore += weight;
        if (userAnswers[index] === q.answer) {
            totalScore += weight;
        }
    });

    const percentage = Math.round((totalScore / maxPossibleScore) * 100);
    let grade = "";
    if (percentage >= 85) grade = "Excellent (ممتاز)";
    else if (percentage >= 75) grade = "Very Good (جيد جداً)";
    else if (percentage >= 65) grade = "Good (جيد)";
    else if (percentage >= 50) grade = "Pass (مقبول)";
    else grade = "Fail (راسب)";

    document.getElementById('quiz-container').classList.add('hidden');
    document.getElementById('result-page').classList.remove('hidden');
    
    document.getElementById('total-score').innerText = `${totalScore} / ${maxPossibleScore}`;
    document.getElementById('percentage').innerText = percentage;
    document.getElementById('grade').innerText = grade;
}

function showReview() {
    document.getElementById('result-page').classList.add('hidden');
    document.getElementById('review-section').classList.remove('hidden');
    
    const container = document.getElementById('review-container');
    let html = "";

    questions.forEach((q, index) => {
        const userAnswerIndex = userAnswers[index];
        const isCorrect = userAnswerIndex === q.answer;
        
        html += `
            <div class="review-item">
                <p><strong>Question ${index + 1}:</strong> ${q.q}</p>
                <p>Your Answer: <span class="${isCorrect ? 'correct-ans' : 'wrong-ans'}">
                    ${userAnswerIndex !== null ? q.options[userAnswerIndex] : 'No answer'}
                </span> ${isCorrect ? '✅' : '❌'}</p>
                ${!isCorrect ? `<p>Correct Answer: <span class="correct-ans">${q.options[q.answer]}</span></p>` : ''}
                <div class="explanation"><strong>Explanation:</strong> ${q.explanation}</div>
            </div>
        `;
    });

    container.innerHTML = html;
}

// Start Quiz
loadQuestion();