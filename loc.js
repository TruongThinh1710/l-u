const mammoth = require("mammoth");
const fs = require("fs");
const path = require("path");
const officegen = require("officegen");

// Function to extract and write strings to .doc files
async function extractAndWriteStrings(docxFilePath) {
    try {
        const result = await mammoth.extractRawText({ path: docxFilePath });
        const text = result.value;
        const lines = text.split("\n");
        const outputFiles = {
            "Câu": [],
            "A": [],
            "B": [],
            "C": [],
            "D": []
        };
        let currentPrefix = null;

        for (let line of lines) {
            line = line.trim();
            if (line.startsWith("Câu")) {
                currentPrefix = "Câu";
                outputFiles[currentPrefix].push({ text: line, isFirstLine: true });
            } else if (line.startsWith("A")) {
                currentPrefix = "A";
                outputFiles[currentPrefix].push({ text: line, isFirstLine: true });
            } else if (line.startsWith("B")) {
                currentPrefix = "B";
                outputFiles[currentPrefix].push({ text: line, isFirstLine: true });
            } else if (line.startsWith("C")) {
                currentPrefix = "C";
                outputFiles[currentPrefix].push({ text: line, isFirstLine: true });
            } else if (line.startsWith("D")) {
                currentPrefix = "D";
                outputFiles[currentPrefix].push({ text: line, isFirstLine: true });
            } else if (currentPrefix !== null) {
                outputFiles[currentPrefix].push({ text: line, isFirstLine: false });
            }
        }

        // Create the output directory if it does not exist
        const outputDir = path.join(process.cwd(), "soc");
        if (!fs.existsSync(outputDir)) {
            fs.mkdirSync(outputDir);
        }

        // Create and write .doc files
        for (let category in outputFiles) {
            const outputFileLines = outputFiles[category].map(item => item.isFirstLine ? item.text : `\n${item.text}`);
            const outputFileContent = outputFileLines.join(""); // Join lines without separating them
            const outputFileName = `${category.toLowerCase()}_strings.docx`;
            const outputFilePath = path.join(outputDir, outputFileName);

            const docx = officegen('docx');
            const pObj = docx.createP();
            pObj.addText(outputFileContent);
            const out = fs.createWriteStream(outputFilePath);
            docx.generate(out);
            console.log(`Created file: ${outputFileName}`);
        }
    } catch (err) {
        console.log("An error occurred:", err);
    }
}

// Create a readline interface to read user input
const rl = require('readline').createInterface({
    input: process.stdin,
    output: process.stdout
});

// Ask the user to input the path to the .docx file
rl.question('Enter the path to the .docx file: ', (filePath) => {
    if (!fs.existsSync(filePath)) {
        console.log('File does not exist.');
        rl.close();
        return;
    }

    // Call the function to extract and write strings
    extractAndWriteStrings(filePath);
    rl.close();
});
