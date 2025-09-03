import xlsx from 'xlsx';
import { writeFileSync } from 'fs';
import { readFileSync } from "fs";
import path from 'path';

//Receive values from cmd 
const input_file = process.argv[2];
const output_file = process.argv[3];

//Collect the file extention 
const fileExt_Input = path.extname(input_file).toLowerCase();
const fileExt_Output = path.extname(output_file).toLowerCase();

//Verify if the input file in JSON, XLSX or other
if (fileExt_Input === '.json') { 
  //Verify if the output file is set to a .xlsx format   
  if (fileExt_Output === '.xlsx') {
    //Convert JSON => XLSX
    convertJsonFileToXlsx(input_file);
  }
  else {
    console.error("Output format is not valid, try again :)")
  }
} else if (fileExt_Input === '.xlsx') {
  //Verify if the output file is set to a .json format   
  if (fileExt_Output === '.json') {
    //Convert XLSX => JSON
    convertExcelFileToJson(input_file);
  }
  else {
    console.error("Output format is not valid, try again :)")
  }
} else {
    //Return error
    console.error("Format added is not JSON or XLSX, try again :)")
}

function convertExcelFileToJson(fileName) {
  // Read Excel file
  const file = xlsx.readFile(`../${fileName}`);

  // Get the first sheet from the workbook
  const sheet = file.Sheets[file.SheetNames[0]];

  // Convert the sheet data to array
  const data = xlsx.utils.sheet_to_json(sheet);

  // Create JSON object
  const structuredJson = { sections: [] };

  // Create a map to group fields by section
  const sectionMap = new Map();

  // Loop through each row in the Excel sheet
  data.forEach(row => {
    // Get the section number from the row
    const sectionId = row.section;

    // Get the section title or generate a default one
     const sectionTitle = row.section_title;

    // Get the field name (key)
    const fieldKey = row.field;

    // Create object with label and type
    const fieldData = {
      label: { en: row.label || "" },
      type: row.type || "",
    };

    // If options exist, split them into an array of values
    if (row.options) {
      fieldData.values = row.options.split(",").map(opt => ({
        title: { en: opt.trim() },
        value: opt.trim()
      }));
    }

    // If the section doesn't exist yet, create it
    if (!sectionMap.has(sectionId)) {
      sectionMap.set(sectionId, {
        title: { en: sectionTitle },
        rows: {}
      });
    }

    // Get the section object from the map
    const section = sectionMap.get(sectionId);

    // Determine the next available row index
    const rowIndex = Object.keys(section.rows).length + 1;

    // Add the field to the section's rows
    section.rows[rowIndex] = {
      [fieldKey]: fieldData
    };
  });

  // Convert the map of sections into an array
  structuredJson.sections = Array.from(sectionMap.values());

  // Write the structured JSON to a file
  try {
    writeFileSync(`../${output_file}`, JSON.stringify(structuredJson, null, 2));
  } catch (err) {
    // Log any errors that occur during file writing
    console.error(err);
  }
}


function convertJsonFileToXlsx(fileName) {
  // Read JSON file as text
  const fileContent = readFileSync(`../${fileName}`, 'utf8');

  // Convert the JSON text into a JS object
  const jsonData = JSON.parse(fileContent);

  // Create array to import the data
  const flattenedData = [];

  // Read every section 
  jsonData.sections.forEach((section, index) => {
    // Extract the Title or create one if it does not exists
    const sectionNumber = index + 1;
    const sectionTitle = section.title?.en;
    const rows = section.rows;

  // Extract data from all fields
    const processField = (fieldKey, fieldData) => {
      //Insert into Array created
      flattenedData.push({
        section: sectionNumber,
        section_title: sectionTitle,
        field: fieldKey,      
        label: fieldData.label?.en || "", 
        type: fieldData.type || "",      
        options: fieldData.values?.map(v => v.title?.en).join(", ") || "" 
      });
    };

    // If "rows" is a list
    if (Array.isArray(rows)) {
      rows.forEach(row => {
        Object.entries(row).forEach(([fieldKey, fieldData]) => {
          processField(fieldKey, fieldData);
        });
      });
    }
    // If "rows" is an object with numeric keys
    else if (typeof rows === "object") {
      Object.values(rows).forEach(fields => {
        Object.entries(fields).forEach(([fieldKey, fieldData]) => {
          processField(fieldKey, fieldData);
        });
      });
    }
  });

  // Convert array to XLSX
  const worksheet = xlsx.utils.json_to_sheet(flattenedData, {
    header: ["section", "section_title", "field", "label", "type", "options"]
  });

  // Create a new XLSX file
  const workbook = xlsx.utils.book_new();

  // Add the XLSX info to the file created
  xlsx.utils.book_append_sheet(workbook, worksheet, "Sheet1");

  // Save file
  try {
    xlsx.writeFile(workbook, `../${output_file}`);
  } catch (err) {
    console.error(err); 
  }
}
