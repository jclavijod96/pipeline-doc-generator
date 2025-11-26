import React, { useState, useCallback } from 'react';
import { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, Header, Footer, 
        AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType, PageNumber,
        LevelFormat } from 'docx';

// ============================================================================
// PARSING FUNCTIONS - Extract information from scriptLines
// ============================================================================

// Parse source details from scriptLines
const parseSourceDetails = (scriptLines) => {
  const sources = [];
  const scriptText = scriptLines.join('\n');
  
  // Match source blocks: source(...) ~> sourceName
  const sourceRegex = /source\(output\(([\s\S]*?)\),[\s\S]*?\)[\s\S]*?~>\s*(\w+)/g;
  let match;
  
  while ((match = sourceRegex.exec(scriptText)) !== null) {
    const columnsBlock = match[1];
    const sourceName = match[2];
    
    // Extract columns with types
    const columns = [];
    const columnRegex = /(\w+)\s+as\s+(\w+)/g;
    let colMatch;
    while ((colMatch = columnRegex.exec(columnsBlock)) !== null) {
      columns.push({ name: colMatch[1], type: colMatch[2] });
    }
    
    // Find the full source block to extract query and settings
    const sourceBlockRegex = new RegExp(`source\\(output\\([\\s\\S]*?\\)[\\s\\S]*?\\)\\s*~>\\s*${sourceName}`, 'g');
    const fullMatch = sourceBlockRegex.exec(scriptText);
    
    let query = null;
    let format = 'table';
    let isolationLevel = null;
    
    if (fullMatch) {
      const block = fullMatch[0];
      
      // Extract query
      const queryMatch = block.match(/query:\s*'([^']*(?:''[^']*)*)'/);
      if (queryMatch) {
        query = queryMatch[1].replace(/\\r\\n/g, '\n').replace(/\\n/g, '\n').replace(/''/g, "'");
      }
      
      // Extract format
      const formatMatch = block.match(/format:\s*'(\w+)'/);
      if (formatMatch) {
        format = formatMatch[1];
      }
      
      // Extract isolation level
      const isolationMatch = block.match(/isolationLevel:\s*'([^']+)'/);
      if (isolationMatch) {
        isolationLevel = isolationMatch[1];
      }
    }
    
    sources.push({
      name: sourceName,
      columns,
      query,
      format,
      isolationLevel,
      hasQuery: !!query
    });
  }
  
  return sources;
};

// Parse sink details from scriptLines
const parseSinkDetails = (scriptLines) => {
  const scriptText = scriptLines.join('\n');
  
  // Find sink block
  const sinkRegex = /(\w+)\s+sink\(([\s\S]*?)\)\s*~>\s*(\w+)/;
  const match = sinkRegex.exec(scriptText);
  
  if (!match) return null;
  
  const inputStream = match[1];
  const sinkBlock = match[2];
  const sinkName = match[3];
  
  // Extract settings
  const settings = {
    name: sinkName,
    inputStream,
    truncate: /truncate:\s*true/.test(sinkBlock),
    deletable: /deletable:\s*true/.test(sinkBlock),
    insertable: /insertable:\s*true/.test(sinkBlock),
    updateable: /updateable:\s*true/.test(sinkBlock),
    upsertable: /upsertable:\s*true/.test(sinkBlock),
    errorHandling: 'stopOnFirstError',
    format: 'table',
    stagingSchema: null,
    columnMapping: []
  };
  
  // Extract error handling
  const errorMatch = sinkBlock.match(/errorHandlingOption:\s*'([^']+)'/);
  if (errorMatch) settings.errorHandling = errorMatch[1];
  
  // Extract format
  const formatMatch = sinkBlock.match(/format:\s*'([^']+)'/);
  if (formatMatch) settings.format = formatMatch[1];
  
  // Extract staging schema
  const schemaMatch = sinkBlock.match(/stagingSchemaName:\s*'([^']+)'/);
  if (schemaMatch) settings.stagingSchema = schemaMatch[1];
  
  // Extract column mapping
  const mapColumnMatch = sinkBlock.match(/mapColumn\(([\s\S]*?)\)/);
  if (mapColumnMatch) {
    const mappingText = mapColumnMatch[1];
    const mappingLines = mappingText.split(',').map(s => s.trim()).filter(s => s);
    
    mappingLines.forEach(line => {
      const parts = line.split('=').map(s => s.trim());
      if (parts.length === 2) {
        settings.columnMapping.push({
          outputColumn: parts[0],
          sourceColumn: parts[1],
          isRenamed: true
        });
      } else if (parts.length === 1 && parts[0]) {
        settings.columnMapping.push({
          outputColumn: parts[0],
          sourceColumn: parts[0],
          isRenamed: false
        });
      }
    });
  }
  
  // Determine update method
  if (settings.upsertable) settings.updateMethod = 'Upsert';
  else if (settings.updateable) settings.updateMethod = 'Update';
  else if (settings.insertable) settings.updateMethod = 'Insert';
  else if (settings.deletable) settings.updateMethod = 'Delete';
  else settings.updateMethod = 'Insert';
  
  return settings;
};

// Generate intelligent transformation descriptions by parsing scriptLines
const generateTransformationDescriptions = (scriptLines, transformations) => {
  const scriptText = scriptLines.join('\n');
  const descriptions = {};
  
  transformations.forEach(t => {
    const name = t.name;
    let desc = "Custom transformation";
    
    // Find the line that ends with ~> transformationName
    const regex = new RegExp(`([^~]+)~>\\s*${name}(?:\\s|$)`, 'm');
    const match = regex.exec(scriptText);
    
    if (match) {
      const line = match[1].trim();
      
      // Parse different transformation types
      if (line.includes('source(')) {
        desc = "Source: Reads data from external source";
      }
      else if (line.includes('parse(')) {
        const parseMatch = line.match(/parse\((\w+)\s*=/);
        if (parseMatch) {
          desc = `Parse: Parses '${parseMatch[1]}' column from JSON into structured fields`;
        } else {
          desc = "Parse: Parses JSON/XML data into structured columns";
        }
      }
      else if (line.includes('foldDown(') || line.includes('flatten')) {
        desc = "Flatten: Expands array elements into individual rows";
      }
      else if (line.includes('select(mapColumn(')) {
        const columnsMatch = line.match(/mapColumn\(([\s\S]*?)\)/);
        if (columnsMatch) {
          const cols = columnsMatch[1].split(',').map(s => s.trim().split('=')[0].trim()).filter(s => s).slice(0, 5);
          desc = `Select: Maps columns [${cols.join(', ')}${cols.length >= 5 ? '...' : ''}]`;
        } else {
          desc = "Select: Selects and renames columns";
        }
      }
      else if (line.includes('join(')) {
        const joinTypeMatch = line.match(/joinType:\s*'(\w+)'/);
        const joinType = joinTypeMatch ? joinTypeMatch[1] : 'inner';
        const conditionMatch = line.match(/,\s*(\w+)\s+join\(/);
        const sourceStream = conditionMatch ? conditionMatch[1] : '';
        
        // Try to extract join condition
        const condMatch = line.match(/join\(([^,]+)/);
        let condition = '';
        if (condMatch) {
          condition = condMatch[1].trim().substring(0, 50);
          if (condMatch[1].length > 50) condition += '...';
        }
        
        desc = `Join (${joinType}): Joins with '${sourceStream}' on ${condition || 'specified condition'}`;
      }
      else if (line.includes('derive(')) {
        const deriveMatch = line.match(/derive\(([\s\S]*?)\)(?:\s*~>|$)/);
        if (deriveMatch) {
          const derivations = deriveMatch[1].split(',').map(s => {
            const parts = s.trim().split('=');
            return parts[0].trim();
          }).filter(s => s).slice(0, 4);
          desc = `Derive: Creates/modifies columns [${derivations.join(', ')}${derivations.length >= 4 ? '...' : ''}]`;
        } else {
          desc = "Derive: Creates or modifies columns with expressions";
        }
      }
      else if (line.includes('filter(')) {
        const filterMatch = line.match(/filter\(([^)]+)\)/);
        if (filterMatch) {
          let condition = filterMatch[1].trim();
          if (condition.length > 60) condition = condition.substring(0, 60) + '...';
          desc = `Filter: Keeps rows where ${condition}`;
        } else {
          desc = "Filter: Filters rows based on condition";
        }
      }
      else if (line.includes('union(')) {
        const byNameMatch = line.match(/byName:\s*(true|false)/);
        const byName = byNameMatch ? byNameMatch[1] === 'true' : false;
        const streamsMatch = line.match(/^([^,]+),\s*(\w+)/);
        let streams = '';
        if (streamsMatch) {
          streams = ` streams '${streamsMatch[1].trim()}' and '${streamsMatch[2]}'`;
        }
        desc = `Union: Combines${streams}${byName ? ' (by name)' : ' (by position)'}`;
      }
      else if (line.includes('window(')) {
        const overMatch = line.match(/over\(([^)]+)\)/);
        const partition = overMatch ? overMatch[1].split(',').map(s => s.trim()).join(', ') : '';
        const aggMatch = line.match(/(\w+)\s*=\s*(min|max|sum|avg|count|first|last)\(/i);
        const agg = aggMatch ? `${aggMatch[2]}() as ${aggMatch[1]}` : 'aggregation';
        desc = `Window: Calculates ${agg} partitioned by [${partition}]`;
      }
      else if (line.includes('keyGenerate(') || line.includes('surrogateKey')) {
        desc = "Surrogate Key: Generates unique auto-increment ID for each row";
      }
      else if (line.includes('aggregate(')) {
        desc = "Aggregate: Groups and aggregates data";
      }
      else if (line.includes('sort(')) {
        desc = "Sort: Orders rows by specified columns";
      }
      else if (line.includes('lookup(')) {
        desc = "Lookup: Performs lookup against reference data";
      }
      else if (line.includes('pivot(')) {
        desc = "Pivot: Transforms rows into columns";
      }
      else if (line.includes('unpivot(')) {
        desc = "Unpivot: Transforms columns into rows";
      }
      else if (line.includes('split(')) {
        desc = "Split: Splits data stream based on conditions";
      }
      else if (line.includes('exists(')) {
        desc = "Exists: Checks for existence in another stream";
      }
    }
    
    descriptions[name] = desc;
  });
  
  return descriptions;
};

// Generate field lineage - tracking fields from input to output
const generateFieldLineage = (scriptLines, sourceDetails, sinkDetails) => {
  if (!sinkDetails || !sinkDetails.columnMapping) return [];
  
  const lineage = [];
  const scriptText = scriptLines.join('\n');
  
  sinkDetails.columnMapping.forEach(mapping => {
    const outputField = mapping.outputColumn;
    const immediateSource = mapping.sourceColumn;
    
    // Track the field backwards through transformations
    let transformations = [];
    let currentField = immediateSource;
    let originSource = null;
    let originField = null;
    
    // Check if it's a generated field
    if (outputField === 'Id' || immediateSource.includes('Id') && scriptText.includes('keyGenerate')) {
      transformations.push('keyGenerate (auto-generated)');
      originSource = 'Generated';
      originField = 'Auto-increment';
    }
    
    // Search for derive transformations affecting this field
    const deriveRegex = new RegExp(`derive\\([^)]*${currentField}\\s*=\\s*([^,)]+)`, 'g');
    let deriveMatch;
    while ((deriveMatch = deriveRegex.exec(scriptText)) !== null) {
      const expression = deriveMatch[1].trim().substring(0, 40);
      transformations.push(`derive: ${expression}`);
    }
    
    // Search for select/rename transformations
    const selectRegex = new RegExp(`${outputField}\\s*=\\s*(\\w+)`, 'g');
    let selectMatch;
    while ((selectMatch = selectRegex.exec(scriptText)) !== null) {
      if (selectMatch[1] !== outputField) {
        currentField = selectMatch[1];
        transformations.push(`rename: ${selectMatch[1]} → ${outputField}`);
      }
    }
    
    // Find origin in sources
    sourceDetails.forEach(source => {
      source.columns.forEach(col => {
        if (col.name === currentField || col.name === immediateSource) {
          originSource = source.name;
          originField = col.name;
        }
      });
    });
    
    // Handle join-derived fields
    if (!originSource) {
      if (currentField.includes('Id') || currentField.includes('_id')) {
        transformations.push('join: from dimension table');
      }
      originSource = 'Derived';
      originField = currentField;
    }
    
    lineage.push({
      outputField,
      originSource: originSource || 'Unknown',
      originField: originField || currentField,
      transformations: transformations.length > 0 ? transformations : ['Direct mapping']
    });
  });
  
  return lineage;
};

// Infer pipeline purpose from metadata
const inferPipelinePurpose = (pipelineName, sourceDetails, sinkDetails, transformations) => {
  const name = pipelineName.toLowerCase();
  const transformationNames = transformations.map(t => t.name.toLowerCase());
  
  let purpose = "";
  let context = "";
  
  // Infer from pipeline name
  if (name.includes('fact_') || name.includes('fact')) {
    purpose = "This pipeline builds a Fact table for analytical/reporting purposes. ";
  } else if (name.includes('dim_') || name.includes('dimension')) {
    purpose = "This pipeline builds a Dimension table for the data warehouse. ";
  } else if (name.includes('stg_') || name.includes('staging')) {
    purpose = "This pipeline stages raw data for further processing. ";
  } else if (name.includes('etl') || name.includes('load')) {
    purpose = "This pipeline performs ETL operations to load data into the target system. ";
  }
  
  // Infer from sources
  const sourceNames = sourceDetails.map(s => s.name.toLowerCase());
  if (sourceNames.some(s => s.includes('time') || s.includes('tracking') || s.includes('hours'))) {
    purpose += "It processes time tracking/timesheet data. ";
    context = "Supports workforce management, project billing, and productivity analysis. ";
  }
  if (sourceNames.some(s => s.includes('user') || s.includes('employee') || s.includes('associate'))) {
    purpose += "It enriches data with employee/user information. ";
    context += "Links transactional data to the employee dimension for HR and management reporting. ";
  }
  if (sourceNames.some(s => s.includes('project'))) {
    purpose += "It associates records with project metadata. ";
    context += "Enables project-level analysis and cost allocation. ";
  }
  if (sourceNames.some(s => s.includes('account') || s.includes('client') || s.includes('customer'))) {
    purpose += "It links data to client/account information. ";
    context += "Supports client billing and account management analytics. ";
  }
  
  // Infer from transformations
  if (transformationNames.some(t => t.includes('parse') || t.includes('flatten'))) {
    purpose += "It parses nested/JSON data structures into flat records. ";
  }
  if (transformationNames.some(t => t.includes('pivot') || t.includes('unpivot'))) {
    purpose += "It transforms data structure (pivot/unpivot operations). ";
  }
  if (transformationNames.some(t => t.includes('window'))) {
    purpose += "It applies window functions for advanced analytics. ";
  }
  if (transformationNames.filter(t => t.includes('join')).length > 2) {
    purpose += "It denormalizes data by joining multiple dimension tables. ";
  }
  if (transformationNames.some(t => t.includes('union'))) {
    purpose += "It consolidates data from multiple streams. ";
  }
  
  // Infer from sink
  if (sinkDetails) {
    if (sinkDetails.truncate) {
      purpose += "It performs a full refresh (truncate and reload) of the target table. ";
    }
    if (sinkDetails.upsertable) {
      purpose += "It performs incremental upserts to the target table. ";
    }
  }
  
  // Default if nothing inferred
  if (!purpose) {
    purpose = "This pipeline transforms and loads data from source systems to the target destination.";
  }
  if (!context) {
    context = "Supports data integration and analytics requirements. Users should document specific business use cases.";
  }
  
  return { purpose: purpose.trim(), context: context.trim() };
};

// ============================================================================
// TABLE STYLING
// ============================================================================

const tableBorder = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const cellBorders = { top: tableBorder, bottom: tableBorder, left: tableBorder, right: tableBorder };
const headerShading = { fill: "2B579A", type: ShadingType.CLEAR };
const altRowShading = { fill: "F5F5F5", type: ShadingType.CLEAR };

const createHeaderCell = (text, width) => {
  return new TableCell({
    borders: cellBorders,
    width: { size: width, type: WidthType.DXA },
    shading: headerShading,
    children: [new Paragraph({ 
      alignment: AlignmentType.CENTER,
      children: [new TextRun({ text: text, bold: true, color: "FFFFFF", size: 22, font: "Arial" })]
    })]
  });
};

const createDataCell = (text, width, isAltRow = false) => {
  return new TableCell({
    borders: cellBorders,
    width: { size: width, type: WidthType.DXA },
    shading: isAltRow ? altRowShading : undefined,
    children: [new Paragraph({ 
      children: [new TextRun({ text: text || "", size: 20, font: "Arial" })]
    })]
  });
};

const createMultiLineCell = (lines, width, isAltRow = false) => {
  return new TableCell({
    borders: cellBorders,
    width: { size: width, type: WidthType.DXA },
    shading: isAltRow ? altRowShading : undefined,
    children: lines.map(line => new Paragraph({ 
      children: [new TextRun({ text: line || "", size: 18, font: "Arial" })]
    }))
  });
};

// ============================================================================
// MAIN APP COMPONENT
// ============================================================================

function App() {
  const [jsonData, setJsonData] = useState(null);
  const [jsonError, setJsonError] = useState("");
  const [generating, setGenerating] = useState(false);
  const [activeTab, setActiveTab] = useState("upload");
  const [dragActive, setDragActive] = useState(false);
  
  // Parsed pipeline data
  const [parsedData, setParsedData] = useState({
    sourceDetails: [],
    sinkDetails: null,
    transformationDescriptions: {},
    fieldLineage: [],
    inferredPurpose: "",
    inferredContext: ""
  });
  
  const [formData, setFormData] = useState({
    author: "",
    department: "",
    creationDate: new Date().toISOString().split('T')[0],
    version: "1.0.0",
    purpose: "",
    businessContext: "",
    environment: "Development",
    status: "Active",
    schedule: "",
    scheduleTime: "",
    timeout: "",
    retryPolicy: "",
    dataEngineer: "",
    dataEngineerEmail: "",
    productOwner: "",
    productOwnerEmail: "",
    supportTeam: "",
    supportTeamEmail: "",
    upstreamDeps: "",
    downstreamDeps: "",
    knownIssues: "",
    proposedImprovements: ""
  });

  const processFile = (file) => {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (event) => {
      try {
        const parsed = JSON.parse(event.target.result);
        if (!parsed.name || !parsed.properties?.typeProperties) {
          setJsonError("Invalid pipeline JSON structure. Expected 'name' and 'properties.typeProperties' fields.");
          setJsonData(null);
          setParsedData({ sourceDetails: [], sinkDetails: null, transformationDescriptions: {}, fieldLineage: [], inferredPurpose: "", inferredContext: "" });
        } else {
          setJsonData(parsed);
          setJsonError("");
          
          // Parse all details from scriptLines
          const scriptLines = parsed.properties.typeProperties.scriptLines || [];
          const transformations = parsed.properties.typeProperties.transformations || [];
          
          const sourceDetails = parseSourceDetails(scriptLines);
          const sinkDetails = parseSinkDetails(scriptLines);
          const transformationDescriptions = generateTransformationDescriptions(scriptLines, transformations);
          const fieldLineage = generateFieldLineage(scriptLines, sourceDetails, sinkDetails);
          const { purpose, context } = inferPipelinePurpose(parsed.name, sourceDetails, sinkDetails, transformations);
          
          setParsedData({
            sourceDetails,
            sinkDetails,
            transformationDescriptions,
            fieldLineage,
            inferredPurpose: purpose,
            inferredContext: context
          });
          
          // Pre-fill purpose and context if empty
          setFormData(prev => ({
            ...prev,
            purpose: prev.purpose || purpose,
            businessContext: prev.businessContext || context
          }));
        }
      } catch (err) {
        setJsonError("Invalid JSON file: " + err.message);
        setJsonData(null);
      }
    };
    reader.readAsText(file);
  };

  const handleFileUpload = useCallback((e) => {
    processFile(e.target.files[0]);
  }, []);

  const handleDrag = useCallback((e) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.type === "dragenter" || e.type === "dragover") {
      setDragActive(true);
    } else if (e.type === "dragleave") {
      setDragActive(false);
    }
  }, []);

  const handleDrop = useCallback((e) => {
    e.preventDefault();
    e.stopPropagation();
    setDragActive(false);
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      processFile(e.dataTransfer.files[0]);
    }
  }, []);

  const handleInputChange = (field, value) => {
    setFormData(prev => ({ ...prev, [field]: value }));
  };

  const generateDocument = async () => {
    if (!jsonData) return;
    setGenerating(true);

    try {
      const pipelineName = jsonData.name;
      const sources = jsonData.properties.typeProperties.sources || [];
      const sinks = jsonData.properties.typeProperties.sinks || [];
      const transformations = jsonData.properties.typeProperties.transformations || [];
      const { sourceDetails, sinkDetails, transformationDescriptions, fieldLineage } = parsedData;

      // ========== BUILD TABLES ==========
      
      // Sources summary table
      const sourcesTableRows = [
        new TableRow({
          tableHeader: true,
          children: [
            createHeaderCell("Source Name", 2500),
            createHeaderCell("Dataset", 2500),
            createHeaderCell("Format", 1500),
            createHeaderCell("Columns", 2860)
          ]
        })
      ];
      sources.forEach((source, index) => {
        const details = sourceDetails.find(s => s.name === source.name) || {};
        const colCount = details.columns ? details.columns.length : 0;
        sourcesTableRows.push(new TableRow({
          children: [
            createDataCell(source.name, 2500, index % 2 === 1),
            createDataCell(source.dataset?.referenceName || "", 2500, index % 2 === 1),
            createDataCell(details.hasQuery ? 'Query' : 'Table', 1500, index % 2 === 1),
            createDataCell(`${colCount} columns`, 2860, index % 2 === 1)
          ]
        }));
      });

      // Source details tables (one per source)
      const sourceDetailSections = [];
      sourceDetails.forEach((source, idx) => {
        sourceDetailSections.push(
          new Paragraph({ 
            spacing: { before: 200 },
            children: [new TextRun({ text: `Source: ${source.name}`, bold: true, size: 22, font: "Arial" })]
          })
        );
        
        if (source.hasQuery) {
          sourceDetailSections.push(
            new Paragraph({ 
              spacing: { before: 100 },
              children: [new TextRun({ text: "Query:", bold: true, size: 20, font: "Arial" })]
            }),
            new Paragraph({ 
              shading: { fill: "F5F5F5", type: ShadingType.CLEAR },
              spacing: { before: 50, after: 100 },
              children: [new TextRun({ text: source.query || "", size: 18, font: "Consolas" })]
            })
          );
        } else {
          sourceDetailSections.push(
            new Paragraph({ 
              spacing: { before: 100 },
              children: [new TextRun({ text: "Loads complete table", italics: true, size: 20, font: "Arial" })]
            })
          );
        }
        
        // Columns table for this source
        const colRows = [
          new TableRow({
            tableHeader: true,
            children: [
              createHeaderCell("Column Name", 4680),
              createHeaderCell("Data Type", 4680)
            ]
          })
        ];
        source.columns.forEach((col, i) => {
          colRows.push(new TableRow({
            children: [
              createDataCell(col.name, 4680, i % 2 === 1),
              createDataCell(col.type, 4680, i % 2 === 1)
            ]
          }));
        });
        sourceDetailSections.push(new Table({ columnWidths: [4680, 4680], rows: colRows }));
        sourceDetailSections.push(new Paragraph({ children: [] }));
      });

      // Sink settings table
      const sinkSettingsRows = [
        new TableRow({ children: [createHeaderCell("Setting", 4680), createHeaderCell("Value", 4680)] })
      ];
      if (sinkDetails) {
        sinkSettingsRows.push(
          new TableRow({ children: [createDataCell("Sink Name", 4680), createDataCell(sinkDetails.name, 4680)] }),
          new TableRow({ children: [createDataCell("Input Stream", 4680, true), createDataCell(sinkDetails.inputStream, 4680, true)] }),
          new TableRow({ children: [createDataCell("Update Method", 4680), createDataCell(sinkDetails.updateMethod, 4680)] }),
          new TableRow({ children: [createDataCell("Truncate Table", 4680, true), createDataCell(sinkDetails.truncate ? "Yes" : "No", 4680, true)] }),
          new TableRow({ children: [createDataCell("Insertable", 4680), createDataCell(sinkDetails.insertable ? "Yes" : "No", 4680)] }),
          new TableRow({ children: [createDataCell("Updateable", 4680, true), createDataCell(sinkDetails.updateable ? "Yes" : "No", 4680, true)] }),
          new TableRow({ children: [createDataCell("Upsertable", 4680), createDataCell(sinkDetails.upsertable ? "Yes" : "No", 4680)] }),
          new TableRow({ children: [createDataCell("Deletable", 4680, true), createDataCell(sinkDetails.deletable ? "Yes" : "No", 4680, true)] }),
          new TableRow({ children: [createDataCell("Error Handling", 4680), createDataCell(sinkDetails.errorHandling, 4680)] }),
          new TableRow({ children: [createDataCell("Staging Schema", 4680, true), createDataCell(sinkDetails.stagingSchema || "N/A", 4680, true)] })
        );
      }

      // Output columns table
      const outputColRows = [
        new TableRow({
          tableHeader: true,
          children: [
            createHeaderCell("Output Column", 3120),
            createHeaderCell("Source Column", 3120),
            createHeaderCell("Renamed", 3120)
          ]
        })
      ];
      if (sinkDetails && sinkDetails.columnMapping) {
        sinkDetails.columnMapping.forEach((col, i) => {
          outputColRows.push(new TableRow({
            children: [
              createDataCell(col.outputColumn, 3120, i % 2 === 1),
              createDataCell(col.sourceColumn, 3120, i % 2 === 1),
              createDataCell(col.isRenamed ? "Yes" : "No", 3120, i % 2 === 1)
            ]
          }));
        });
      }

      // Field lineage table
      const lineageRows = [
        new TableRow({
          tableHeader: true,
          children: [
            createHeaderCell("Output Field", 2000),
            createHeaderCell("Origin Source", 2000),
            createHeaderCell("Origin Field", 2000),
            createHeaderCell("Transformations Applied", 3360)
          ]
        })
      ];
      fieldLineage.forEach((item, i) => {
        lineageRows.push(new TableRow({
          children: [
            createDataCell(item.outputField, 2000, i % 2 === 1),
            createDataCell(item.originSource, 2000, i % 2 === 1),
            createDataCell(item.originField, 2000, i % 2 === 1),
            createMultiLineCell(item.transformations, 3360, i % 2 === 1)
          ]
        }));
      });

      // Transformations table with intelligent descriptions
      const transformTableRows = [
        new TableRow({
          tableHeader: true,
          children: [
            createHeaderCell("#", 600),
            createHeaderCell("Transformation", 2800),
            createHeaderCell("Description", 5960)
          ]
        })
      ];
      transformations.forEach((t, index) => {
        const desc = transformationDescriptions[t.name] || "Custom transformation";
        transformTableRows.push(new TableRow({
          children: [
            createDataCell((index + 1).toString(), 600, index % 2 === 1),
            createDataCell(t.name, 2800, index % 2 === 1),
            createDataCell(desc, 5960, index % 2 === 1)
          ]
        }));
      });

      // Sinks table
      const sinksTableRows = [
        new TableRow({
          tableHeader: true,
          children: [
            createHeaderCell("Sink Name", 3120),
            createHeaderCell("Dataset Reference", 3120),
            createHeaderCell("Type", 3120)
          ]
        })
      ];
      sinks.forEach((sink, index) => {
        sinksTableRows.push(new TableRow({
          children: [
            createDataCell(sink.name, 3120, index % 2 === 1),
            createDataCell(sink.dataset?.referenceName || "", 3120, index % 2 === 1),
            createDataCell(sink.dataset?.type || "", 3120, index % 2 === 1)
          ]
        }));
      });

      // ========== BUILD DOCUMENT ==========
      
      const doc = new Document({
        styles: {
          default: { document: { run: { font: "Arial", size: 22 } } },
          paragraphStyles: [
            { id: "Title", name: "Title", basedOn: "Normal",
              run: { size: 48, bold: true, color: "2B579A", font: "Arial" },
              paragraph: { spacing: { before: 0, after: 240 }, alignment: AlignmentType.CENTER } },
            { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
              run: { size: 32, bold: true, color: "2B579A", font: "Arial" },
              paragraph: { spacing: { before: 360, after: 120 }, outlineLevel: 0 } },
            { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
              run: { size: 26, bold: true, color: "404040", font: "Arial" },
              paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1 } },
            { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
              run: { size: 22, bold: true, color: "404040", font: "Arial" },
              paragraph: { spacing: { before: 200, after: 100 }, outlineLevel: 2 } }
          ]
        },
        numbering: {
          config: [
            { reference: "bullet-list",
              levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
                style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
            { reference: "numbered-list",
              levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
                style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }
          ]
        },
        sections: [{
          properties: {
            page: { margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } }
          },
          headers: {
            default: new Header({ children: [new Paragraph({ 
              alignment: AlignmentType.RIGHT,
              children: [new TextRun({ text: "Data Pipeline Documentation", italics: true, size: 18, color: "808080", font: "Arial" })]
            })] })
          },
          footers: {
            default: new Footer({ children: [new Paragraph({ 
              alignment: AlignmentType.CENTER,
              children: [
                new TextRun({ text: "Page ", size: 18, color: "808080", font: "Arial" }),
                new TextRun({ children: [PageNumber.CURRENT], size: 18, color: "808080", font: "Arial" }),
                new TextRun({ text: " of ", size: 18, color: "808080", font: "Arial" }),
                new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 18, color: "808080", font: "Arial" })
              ]
            })] })
          },
          children: [
            // ===== TITLE =====
            new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun("ETL Pipeline Documentation")] }),
            new Paragraph({ 
              alignment: AlignmentType.CENTER, spacing: { after: 480 },
              children: [new TextRun({ text: pipelineName, size: 28, color: "666666", font: "Arial" })]
            }),

            // ===== 1. DOCUMENT CONTROL =====
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("1. Document Control")] }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("1.1 Document Information")] }),
            new Table({
              columnWidths: [3120, 6240],
              rows: [
                new TableRow({ children: [createHeaderCell("Field", 3120), createHeaderCell("Value", 6240)] }),
                new TableRow({ children: [createDataCell("Pipeline Name", 3120), createDataCell(pipelineName, 6240)] }),
                new TableRow({ children: [createDataCell("Type", 3120, true), createDataCell(jsonData.properties?.type || "MappingDataFlow", 6240, true)] }),
                new TableRow({ children: [createDataCell("Author", 3120), createDataCell(formData.author, 6240)] }),
                new TableRow({ children: [createDataCell("Department", 3120, true), createDataCell(formData.department, 6240, true)] }),
                new TableRow({ children: [createDataCell("Environment", 3120), createDataCell(formData.environment, 6240)] }),
                new TableRow({ children: [createDataCell("Status", 3120, true), createDataCell(formData.status, 6240, true)] }),
                new TableRow({ children: [createDataCell("Created", 3120), createDataCell(formData.creationDate, 6240)] }),
                new TableRow({ children: [createDataCell("Version", 3120, true), createDataCell(formData.version, 6240, true)] })
              ]
            }),
            new Paragraph({ children: [] }),

            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("1.2 Version History")] }),
            new Table({
              columnWidths: [1560, 1560, 2340, 3900],
              rows: [
                new TableRow({ tableHeader: true, children: [
                  createHeaderCell("Version", 1560), createHeaderCell("Date", 1560),
                  createHeaderCell("Author", 2340), createHeaderCell("Changes", 3900)
                ]}),
                new TableRow({ children: [
                  createDataCell(formData.version, 1560), createDataCell(formData.creationDate, 1560),
                  createDataCell(formData.author, 2340), createDataCell("Initial version", 3900)
                ]})
              ]
            }),
            new Paragraph({ children: [] }),

            // ===== 2. PIPELINE OVERVIEW =====
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("2. Pipeline Overview")] }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("2.1 Purpose")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: formData.purpose || "[Purpose not specified]", size: 22, font: "Arial" })]
            }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("2.2 Business Context")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: formData.businessContext || "[Business context not specified]", size: 22, font: "Arial" })]
            }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("2.3 Pipeline Diagram")] }),
            new Paragraph({ 
              spacing: { after: 60 },
              children: [new TextRun({ text: "[Insert pipeline diagram below]", italics: true, size: 20, font: "Arial", color: "808080" })]
            }),
            new Paragraph({
              border: { top: { style: BorderStyle.DASHED, size: 1, color: "CCCCCC" },
                        bottom: { style: BorderStyle.DASHED, size: 1, color: "CCCCCC" },
                        left: { style: BorderStyle.DASHED, size: 1, color: "CCCCCC" },
                        right: { style: BorderStyle.DASHED, size: 1, color: "CCCCCC" } },
              shading: { fill: "FAFAFA", type: ShadingType.CLEAR },
              spacing: { before: 100, after: 200 },
              children: [new TextRun({ text: "\n\n\n[Diagram placeholder - paste or insert image here]\n\n\n", size: 20, font: "Arial", color: "AAAAAA" })]
            }),

            // ===== 3. DATA SOURCES =====
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("3. Data Sources")] }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("3.1 Sources Summary")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: `This pipeline reads from ${sources.length} data source(s):`, size: 22, font: "Arial" })]
            }),
            new Table({ columnWidths: [2500, 2500, 1500, 2860], rows: sourcesTableRows }),
            new Paragraph({ children: [] }),

            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("3.2 Source Details & Input Schema")] }),
            ...sourceDetailSections,

            // ===== 4. DATA SINKS =====
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("4. Data Sinks (Destinations)")] }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("4.1 Sinks Summary")] }),
            new Table({ columnWidths: [3120, 3120, 3120], rows: sinksTableRows }),
            new Paragraph({ children: [] }),

            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("4.2 Sink Settings")] }),
            new Table({ columnWidths: [4680, 4680], rows: sinkSettingsRows }),
            new Paragraph({ children: [] }),

            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("4.3 Output Schema")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: "The following columns are written to the destination:", size: 22, font: "Arial" })]
            }),
            new Table({ columnWidths: [3120, 3120, 3120], rows: outputColRows }),
            new Paragraph({ children: [] }),

            // ===== 5. FIELD MAPPING & LINEAGE =====
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("5. Field Mapping & Lineage")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: "This section shows how each output field is derived from source fields through transformations:", size: 22, font: "Arial" })]
            }),
            new Table({ columnWidths: [2000, 2000, 2000, 3360], rows: lineageRows }),
            new Paragraph({ children: [] }),

            // ===== 6. TRANSFORMATIONS =====
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("6. Transformations")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: `This pipeline contains ${transformations.length} transformation(s):`, size: 22, font: "Arial" })]
            }),
            new Table({ columnWidths: [600, 2800, 5960], rows: transformTableRows }),
            new Paragraph({ children: [] }),

            // ===== 7. DEPENDENCIES =====
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("7. Dependencies")] }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("7.1 Upstream Dependencies")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: formData.upstreamDeps || "[Not specified]", size: 22, font: "Arial", italics: !formData.upstreamDeps })]
            }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("7.2 Downstream Dependencies")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: formData.downstreamDeps || "[Not specified]", size: 22, font: "Arial", italics: !formData.downstreamDeps })]
            }),

            // ===== 8. SCHEDULING =====
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("8. Scheduling & Execution")] }),
            new Table({
              columnWidths: [3120, 6240],
              rows: [
                new TableRow({ children: [createHeaderCell("Parameter", 3120), createHeaderCell("Value", 6240)] }),
                new TableRow({ children: [createDataCell("Schedule", 3120), createDataCell(formData.schedule || "[Not specified]", 6240)] }),
                new TableRow({ children: [createDataCell("Execution Time", 3120, true), createDataCell(formData.scheduleTime || "[Not specified]", 6240, true)] }),
                new TableRow({ children: [createDataCell("Timeout", 3120), createDataCell(formData.timeout || "[Not specified]", 6240)] }),
                new TableRow({ children: [createDataCell("Retry Policy", 3120, true), createDataCell(formData.retryPolicy || "[Not specified]", 6240, true)] })
              ]
            }),
            new Paragraph({ children: [] }),

            // ===== 9. KNOWN ISSUES & IMPROVEMENTS =====
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("9. Known Issues & Proposed Improvements")] }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("9.1 Known Issues / Bugs")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: formData.knownIssues || "[No known issues documented]", size: 22, font: "Arial", italics: !formData.knownIssues })]
            }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("9.2 Proposed Improvements")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: formData.proposedImprovements || "[No improvements proposed]", size: 22, font: "Arial", italics: !formData.proposedImprovements })]
            }),

            // ===== 10. CHANGE MANAGEMENT =====
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("10. Change Management")] }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("10.1 Versioning Strategy")] }),
            new Paragraph({ 
              spacing: { after: 60 },
              children: [new TextRun({ text: "This pipeline follows Semantic Versioning (SemVer):", size: 22, font: "Arial" })]
            }),
            new Paragraph({ 
              numbering: { reference: "bullet-list", level: 0 },
              children: [new TextRun({ text: "MAJOR (X.0.0): Breaking changes to output schema or behavior", size: 22, font: "Arial" })]
            }),
            new Paragraph({ 
              numbering: { reference: "bullet-list", level: 0 },
              children: [new TextRun({ text: "MINOR (0.X.0): New features, backward-compatible changes", size: 22, font: "Arial" })]
            }),
            new Paragraph({ 
              numbering: { reference: "bullet-list", level: 0 },
              children: [new TextRun({ text: "PATCH (0.0.X): Bug fixes, performance improvements", size: 22, font: "Arial" })]
            }),
            new Paragraph({ children: [] }),

            // ===== 11. CONTACTS =====
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("11. Contact Information")] }),
            new Table({
              columnWidths: [2340, 3120, 3900],
              rows: [
                new TableRow({ children: [createHeaderCell("Role", 2340), createHeaderCell("Name", 3120), createHeaderCell("Email", 3900)] }),
                new TableRow({ children: [createDataCell("Data Engineer", 2340), createDataCell(formData.dataEngineer, 3120), createDataCell(formData.dataEngineerEmail, 3900)] }),
                new TableRow({ children: [createDataCell("Product Owner", 2340, true), createDataCell(formData.productOwner, 3120, true), createDataCell(formData.productOwnerEmail, 3900, true)] }),
                new TableRow({ children: [createDataCell("Support Team", 2340), createDataCell(formData.supportTeam, 3120), createDataCell(formData.supportTeamEmail, 3900)] })
              ]
            })
          ]
        }]
      });

      const blob = await Packer.toBlob(doc);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `${pipelineName}_Documentation.docx`;
      a.click();
      URL.revokeObjectURL(url);
    } catch (err) {
      console.error("Error generating document:", err);
      alert("Error generating document: " + err.message);
    } finally {
      setGenerating(false);
    }
  };

  // ========== UI COMPONENTS ==========

  const tabs = [
    { id: "upload", label: "1. Upload JSON", icon: "📁" },
    { id: "info", label: "2. Document Info", icon: "📋" },
    { id: "pipeline", label: "3. Pipeline Details", icon: "🔧" },
    { id: "schedule", label: "4. Scheduling", icon: "⏰" },
    { id: "issues", label: "5. Issues", icon: "🐛" },
    { id: "contacts", label: "6. Contacts", icon: "👥" },
    { id: "preview", label: "7. Preview", icon: "👁" },
    { id: "generate", label: "8. Generate", icon: "✨" }
  ];

  const currentTabIndex = tabs.findIndex(t => t.id === activeTab);
  const progress = ((currentTabIndex + 1) / tabs.length) * 100;

  return (
    <div className="min-h-screen bg-gradient-to-br from-blue-50 to-indigo-100">
      {/* Header */}
      <header className="bg-white shadow-sm border-b border-gray-200">
        <div className="max-w-5xl mx-auto px-6 py-4">
          <h1 className="text-2xl font-bold text-blue-800">ETL Pipeline Documentation Generator</h1>
          <p className="text-gray-600 text-sm mt-1">Generate standardized documentation for your data pipelines</p>
        </div>
      </header>

      <main className="max-w-5xl mx-auto px-6 py-8">
        {/* Progress Bar */}
        <div className="mb-6">
          <div className="flex justify-between text-xs text-gray-500 mb-2">
            <span>Progress</span>
            <span>{currentTabIndex + 1} of {tabs.length}</span>
          </div>
          <div className="h-2 bg-gray-200 rounded-full overflow-hidden">
            <div className="h-full bg-blue-600 transition-all duration-300 ease-out" style={{ width: `${progress}%` }} />
          </div>
        </div>

        {/* Tabs */}
        <div className="flex flex-wrap gap-2 mb-6">
          {tabs.map((tab, index) => (
            <button key={tab.id} onClick={() => setActiveTab(tab.id)}
              className={`flex items-center gap-2 px-4 py-2 rounded-lg text-sm font-medium transition-all duration-200 ${
                activeTab === tab.id ? 'bg-blue-600 text-white shadow-md' 
                  : index < currentTabIndex ? 'bg-green-100 text-green-700 hover:bg-green-200'
                  : 'bg-white text-gray-600 hover:bg-gray-50 shadow-sm'
              }`}>
              <span>{tab.icon}</span>
              <span className="hidden sm:inline">{tab.label}</span>
              <span className="sm:hidden">{index + 1}</span>
            </button>
          ))}
        </div>

        {/* Content Card */}
        <div className="bg-white rounded-xl shadow-lg p-6 md:p-8">
          
          {/* Tab 1: Upload */}
          {activeTab === "upload" && (
            <div>
              <h2 className="text-xl font-semibold text-gray-800 mb-4">Upload Pipeline JSON</h2>
              <p className="text-gray-600 mb-6">Upload your Azure Data Factory or similar pipeline JSON file to get started.</p>
              
              <div className={`border-2 border-dashed rounded-xl p-10 text-center transition-colors ${
                  dragActive ? 'border-blue-500 bg-blue-50' : 'border-gray-300 hover:border-gray-400'}`}
                onDragEnter={handleDrag} onDragLeave={handleDrag} onDragOver={handleDrag} onDrop={handleDrop}>
                <input type="file" accept=".json" onChange={handleFileUpload} className="hidden" id="json-upload" />
                <label htmlFor="json-upload" className="cursor-pointer">
                  <div className="text-gray-500">
                    <svg className="mx-auto h-16 w-16 mb-4 text-gray-400" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                      <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={1.5} d="M7 16a4 4 0 01-.88-7.903A5 5 0 1115.9 6L16 6a5 5 0 011 9.9M15 13l-3-3m0 0l-3 3m3-3v12" />
                    </svg>
                    <p className="text-lg font-medium text-gray-700">Drop your JSON file here</p>
                    <p className="text-sm mt-1">or click to browse</p>
                  </div>
                </label>
              </div>
              
              {jsonError && (
                <div className="mt-4 p-4 bg-red-50 border border-red-200 text-red-700 rounded-lg flex items-start gap-3">
                  <span className="text-red-500">⚠️</span>
                  <div><p className="font-medium">Error loading file</p><p className="text-sm">{jsonError}</p></div>
                </div>
              )}
              
              {jsonData && (
                <div className="mt-4 p-4 bg-green-50 border border-green-200 rounded-lg">
                  <div className="flex items-start gap-3">
                    <span className="text-green-500 text-xl">✓</span>
                    <div className="flex-1">
                      <p className="font-semibold text-green-800">Pipeline loaded successfully!</p>
                      <p className="text-green-700 mt-1 font-mono text-sm bg-green-100 inline-block px-2 py-1 rounded">{jsonData.name}</p>
                      <div className="grid grid-cols-3 gap-4 mt-3">
                        <div className="bg-white rounded-lg p-3 text-center">
                          <p className="text-2xl font-bold text-blue-600">{parsedData.sourceDetails.length}</p>
                          <p className="text-xs text-gray-500">Sources</p>
                        </div>
                        <div className="bg-white rounded-lg p-3 text-center">
                          <p className="text-2xl font-bold text-purple-600">{jsonData.properties?.typeProperties?.transformations?.length || 0}</p>
                          <p className="text-xs text-gray-500">Transformations</p>
                        </div>
                        <div className="bg-white rounded-lg p-3 text-center">
                          <p className="text-2xl font-bold text-green-600">{parsedData.fieldLineage.length}</p>
                          <p className="text-xs text-gray-500">Output Fields</p>
                        </div>
                      </div>
                    </div>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* Tab 2: Document Info */}
          {activeTab === "info" && (
            <div>
              <h2 className="text-xl font-semibold text-gray-800 mb-4">Document Information</h2>
              <p className="text-gray-600 mb-6">Provide metadata about this documentation.</p>
              
              <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Author <span className="text-red-500">*</span></label>
                  <input type="text" value={formData.author} onChange={(e) => handleInputChange('author', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500" placeholder="Your full name" />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Department / Team</label>
                  <input type="text" value={formData.department} onChange={(e) => handleInputChange('department', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500" placeholder="e.g., Data Engineering" />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Creation Date</label>
                  <input type="date" value={formData.creationDate} onChange={(e) => handleInputChange('creationDate', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500" />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Version</label>
                  <input type="text" value={formData.version} onChange={(e) => handleInputChange('version', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500" placeholder="1.0.0" />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Environment</label>
                  <select value={formData.environment} onChange={(e) => handleInputChange('environment', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
                    <option>Development</option><option>Staging</option><option>Production</option>
                  </select>
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Status</label>
                  <select value={formData.status} onChange={(e) => handleInputChange('status', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
                    <option>Active</option><option>Under Review</option><option>Deprecated</option>
                  </select>
                </div>
              </div>
            </div>
          )}

          {/* Tab 3: Pipeline Details */}
          {activeTab === "pipeline" && (
            <div>
              <h2 className="text-xl font-semibold text-gray-800 mb-4">Pipeline Details</h2>
              {parsedData.inferredPurpose && (
                <div className="mb-4 p-3 bg-blue-50 border border-blue-200 rounded-lg text-sm text-blue-800">
                  💡 Purpose and context have been auto-generated based on the pipeline structure. Feel free to edit them.
                </div>
              )}
              
              <div className="space-y-5">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Purpose / Description</label>
                  <textarea value={formData.purpose} onChange={(e) => handleInputChange('purpose', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-3 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 h-28 resize-none"
                    placeholder="What does this pipeline do? What problem does it solve?" />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Business Context</label>
                  <textarea value={formData.businessContext} onChange={(e) => handleInputChange('businessContext', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-3 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 h-28 resize-none"
                    placeholder="Why was this pipeline created? Who are the stakeholders?" />
                </div>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">Upstream Dependencies</label>
                    <textarea value={formData.upstreamDeps} onChange={(e) => handleInputChange('upstreamDeps', e.target.value)}
                      className="w-full border border-gray-300 rounded-lg px-4 py-3 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 h-24 resize-none"
                      placeholder="Tables, pipelines, or systems this depends on..." />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">Downstream Dependencies</label>
                    <textarea value={formData.downstreamDeps} onChange={(e) => handleInputChange('downstreamDeps', e.target.value)}
                      className="w-full border border-gray-300 rounded-lg px-4 py-3 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 h-24 resize-none"
                      placeholder="Reports, dashboards, or systems that use this data..." />
                  </div>
                </div>
              </div>
            </div>
          )}

          {/* Tab 4: Scheduling */}
          {activeTab === "schedule" && (
            <div>
              <h2 className="text-xl font-semibold text-gray-800 mb-4">Scheduling & Execution</h2>
              <p className="text-gray-600 mb-6">Configure when and how this pipeline runs.</p>
              
              <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Schedule Frequency</label>
                  <select value={formData.schedule} onChange={(e) => handleInputChange('schedule', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500">
                    <option value="">Select frequency...</option>
                    <option>Every 15 minutes</option><option>Hourly</option><option>Daily</option><option>Weekly</option><option>Monthly</option><option>On-demand</option>
                  </select>
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Execution Time</label>
                  <input type="text" value={formData.scheduleTime} onChange={(e) => handleInputChange('scheduleTime', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500" placeholder="e.g., 06:00 UTC" />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Timeout</label>
                  <input type="text" value={formData.timeout} onChange={(e) => handleInputChange('timeout', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500" placeholder="e.g., 2 hours" />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Retry Policy</label>
                  <input type="text" value={formData.retryPolicy} onChange={(e) => handleInputChange('retryPolicy', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500" placeholder="e.g., 3 retries with 10 min interval" />
                </div>
              </div>
            </div>
          )}

          {/* Tab 5: Issues & Improvements */}
          {activeTab === "issues" && (
            <div>
              <h2 className="text-xl font-semibold text-gray-800 mb-4">Known Issues & Proposed Improvements</h2>
              <p className="text-gray-600 mb-6">Document any known issues and future improvement ideas.</p>
              
              <div className="space-y-5">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">🐛 Known Issues / Bugs</label>
                  <textarea value={formData.knownIssues} onChange={(e) => handleInputChange('knownIssues', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-3 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 h-32 resize-none"
                    placeholder="List any known issues, bugs, or limitations..." />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">💡 Proposed Improvements</label>
                  <textarea value={formData.proposedImprovements} onChange={(e) => handleInputChange('proposedImprovements', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-3 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 h-32 resize-none"
                    placeholder="Ideas for future enhancements, optimizations, or new features..." />
                </div>
              </div>
            </div>
          )}

          {/* Tab 6: Contacts */}
          {activeTab === "contacts" && (
            <div>
              <h2 className="text-xl font-semibold text-gray-800 mb-4">Contact Information</h2>
              <p className="text-gray-600 mb-6">Add team members responsible for this pipeline.</p>
              
              <div className="space-y-6">
                {[
                  { label: "Data Engineer", name: "dataEngineer", email: "dataEngineerEmail", icon: "👨‍💻" },
                  { label: "Product Owner", name: "productOwner", email: "productOwnerEmail", icon: "👔" },
                  { label: "Support Team", name: "supportTeam", email: "supportTeamEmail", icon: "🛟" }
                ].map(({ label, name, email, icon }) => (
                  <div key={name} className="p-4 bg-gray-50 rounded-lg">
                    <p className="font-medium text-gray-700 mb-3">{icon} {label}</p>
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                      <input type="text" value={formData[name]} onChange={(e) => handleInputChange(name, e.target.value)}
                        className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 bg-white" placeholder="Name" />
                      <input type="email" value={formData[email]} onChange={(e) => handleInputChange(email, e.target.value)}
                        className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 bg-white" placeholder="email@company.com" />
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Tab 7: Preview */}
          {activeTab === "preview" && (
            <div>
              <h2 className="text-xl font-semibold text-gray-800 mb-4">Preview Parsed Data</h2>
              
              {!jsonData ? (
                <div className="p-6 bg-yellow-50 border border-yellow-200 rounded-lg text-yellow-800">
                  ⚠️ Please upload a pipeline JSON file first.
                </div>
              ) : (
                <div className="space-y-6">
                  {/* Sources Preview */}
                  <div>
                    <h3 className="font-semibold text-gray-700 mb-2">📥 Sources ({parsedData.sourceDetails.length})</h3>
                    <div className="bg-gray-50 rounded-lg p-4 max-h-48 overflow-auto">
                      {parsedData.sourceDetails.map((s, i) => (
                        <div key={i} className="mb-3 last:mb-0">
                          <p className="font-medium text-sm">{s.name} <span className="text-gray-500">({s.columns.length} columns, {s.hasQuery ? 'Query' : 'Table'})</span></p>
                          {s.hasQuery && <p className="text-xs text-gray-600 font-mono bg-white p-2 rounded mt-1 truncate">{s.query?.substring(0, 100)}...</p>}
                        </div>
                      ))}
                    </div>
                  </div>

                  {/* Sink Preview */}
                  {parsedData.sinkDetails && (
                    <div>
                      <h3 className="font-semibold text-gray-700 mb-2">📤 Sink Settings</h3>
                      <div className="bg-gray-50 rounded-lg p-4 grid grid-cols-2 md:grid-cols-4 gap-3 text-sm">
                        <div><span className="text-gray-500">Method:</span> <span className="font-medium">{parsedData.sinkDetails.updateMethod}</span></div>
                        <div><span className="text-gray-500">Truncate:</span> <span className="font-medium">{parsedData.sinkDetails.truncate ? 'Yes' : 'No'}</span></div>
                        <div><span className="text-gray-500">Error:</span> <span className="font-medium">{parsedData.sinkDetails.errorHandling}</span></div>
                        <div><span className="text-gray-500">Columns:</span> <span className="font-medium">{parsedData.sinkDetails.columnMapping.length}</span></div>
                      </div>
                    </div>
                  )}

                  {/* Field Lineage Preview */}
                  <div>
                    <h3 className="font-semibold text-gray-700 mb-2">🔗 Field Lineage ({parsedData.fieldLineage.length} fields)</h3>
                    <div className="bg-gray-50 rounded-lg p-4 max-h-64 overflow-auto">
                      <table className="w-full text-sm">
                        <thead><tr className="text-left text-gray-500">
                          <th className="pb-2">Output</th><th className="pb-2">Origin</th><th className="pb-2">Transformations</th>
                        </tr></thead>
                        <tbody>
                          {parsedData.fieldLineage.map((f, i) => (
                            <tr key={i} className="border-t border-gray-200">
                              <td className="py-2 font-medium">{f.outputField}</td>
                              <td className="py-2 text-gray-600">{f.originSource}.{f.originField}</td>
                              <td className="py-2 text-gray-500 text-xs">{f.transformations.join(' → ')}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </div>

                  {/* Transformations Preview */}
                  <div>
                    <h3 className="font-semibold text-gray-700 mb-2">⚙️ Transformations ({Object.keys(parsedData.transformationDescriptions).length})</h3>
                    <div className="bg-gray-50 rounded-lg p-4 max-h-64 overflow-auto">
                      {Object.entries(parsedData.transformationDescriptions).slice(0, 10).map(([name, desc], i) => (
                        <div key={i} className="flex gap-2 mb-2 last:mb-0 text-sm">
                          <span className="font-mono text-blue-600 w-40 flex-shrink-0">{name}</span>
                          <span className="text-gray-600">{desc}</span>
                        </div>
                      ))}
                      {Object.keys(parsedData.transformationDescriptions).length > 10 && (
                        <p className="text-gray-400 text-sm mt-2">...and {Object.keys(parsedData.transformationDescriptions).length - 10} more</p>
                      )}
                    </div>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* Tab 8: Generate */}
          {activeTab === "generate" && (
            <div>
              <h2 className="text-xl font-semibold text-gray-800 mb-4">Generate Documentation</h2>
              
              {!jsonData ? (
                <div className="p-6 bg-yellow-50 border border-yellow-200 rounded-lg">
                  <div className="flex items-start gap-3">
                    <span className="text-yellow-500 text-xl">⚠️</span>
                    <div>
                      <p className="font-medium text-yellow-800">No pipeline loaded</p>
                      <p className="text-yellow-700 text-sm mt-1">Please go back to Step 1 and upload a pipeline JSON file.</p>
                      <button onClick={() => setActiveTab("upload")} className="mt-3 text-sm text-yellow-700 underline hover:text-yellow-800">
                        Go to Upload →
                      </button>
                    </div>
                  </div>
                </div>
              ) : (
                <div>
                  <p className="text-gray-600 mb-6">Review your information and generate the documentation.</p>
                  
                  <div className="bg-gray-50 rounded-lg p-5 mb-6">
                    <h3 className="font-semibold text-gray-800 mb-4">📄 Document Summary</h3>
                    <div className="grid grid-cols-2 md:grid-cols-3 gap-4 text-sm">
                      <div><p className="text-gray-500">Pipeline</p><p className="font-medium font-mono">{jsonData.name}</p></div>
                      <div><p className="text-gray-500">Author</p><p className="font-medium">{formData.author || <span className="text-gray-400 italic">Not set</span>}</p></div>
                      <div><p className="text-gray-500">Version</p><p className="font-medium">{formData.version}</p></div>
                      <div><p className="text-gray-500">Environment</p><p className="font-medium">{formData.environment}</p></div>
                      <div><p className="text-gray-500">Status</p><p className="font-medium">{formData.status}</p></div>
                      <div><p className="text-gray-500">Date</p><p className="font-medium">{formData.creationDate}</p></div>
                    </div>
                    
                    <hr className="my-4 border-gray-200" />
                    
                    <div className="grid grid-cols-4 gap-4 text-center">
                      <div><p className="text-2xl font-bold text-blue-600">{parsedData.sourceDetails.length}</p><p className="text-xs text-gray-500">Sources</p></div>
                      <div><p className="text-2xl font-bold text-purple-600">{jsonData.properties?.typeProperties?.transformations?.length || 0}</p><p className="text-xs text-gray-500">Transformations</p></div>
                      <div><p className="text-2xl font-bold text-green-600">{parsedData.fieldLineage.length}</p><p className="text-xs text-gray-500">Output Fields</p></div>
                      <div><p className="text-2xl font-bold text-orange-600">{jsonData.properties?.typeProperties?.sinks?.length || 0}</p><p className="text-xs text-gray-500">Sinks</p></div>
                    </div>
                  </div>
                  
                  <div className="bg-blue-50 border border-blue-200 rounded-lg p-4 mb-6 text-sm text-blue-800">
                    <p className="font-medium mb-1">📋 Document will include:</p>
                    <ul className="list-disc list-inside space-y-1 text-blue-700">
                      <li>Source details with queries and input schemas</li>
                      <li>Sink settings (truncate, update method, error handling)</li>
                      <li>Complete field mapping from input to output</li>
                      <li>Intelligent transformation descriptions</li>
                      <li>Pipeline diagram placeholder</li>
                      <li>Known issues and proposed improvements</li>
                    </ul>
                  </div>
                  
                  <button onClick={generateDocument} disabled={generating}
                    className={`w-full py-4 px-6 rounded-xl font-semibold text-white text-lg transition-all duration-200 flex items-center justify-center gap-2 ${
                      generating ? 'bg-gray-400 cursor-not-allowed' : 'bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-700 hover:to-indigo-700 shadow-lg hover:shadow-xl'}`}>
                    {generating ? (
                      <><svg className="animate-spin h-5 w-5" viewBox="0 0 24 24"><circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" fill="none" /><path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z" /></svg>Generating...</>
                    ) : (
                      <><span>📥</span>Generate & Download DOCX</>
                    )}
                  </button>
                </div>
              )}
            </div>
          )}

          {/* Navigation */}
          <div className="flex justify-between mt-8 pt-6 border-t border-gray-200">
            <button onClick={() => { const i = tabs.findIndex(t => t.id === activeTab); if (i > 0) setActiveTab(tabs[i - 1].id); }}
              disabled={activeTab === "upload"}
              className={`flex items-center gap-2 px-5 py-2.5 rounded-lg font-medium transition-all ${
                activeTab === "upload" ? 'text-gray-300 cursor-not-allowed' : 'text-gray-600 hover:bg-gray-100'}`}>
              ← Previous
            </button>
            <button onClick={() => { const i = tabs.findIndex(t => t.id === activeTab); if (i < tabs.length - 1) setActiveTab(tabs[i + 1].id); }}
              disabled={activeTab === "generate"}
              className={`flex items-center gap-2 px-5 py-2.5 rounded-lg font-medium transition-all ${
                activeTab === "generate" ? 'text-gray-300 cursor-not-allowed' : 'text-blue-600 hover:bg-blue-50'}`}>
              Next →
            </button>
          </div>
        </div>

        {/* Footer */}
        <footer className="mt-8 text-center text-sm text-gray-500">
          <p>Built for Data Engineering teams • Generates standardized DOCX documentation</p>
        </footer>
      </main>
    </div>
  );
}

export default App;
