import React, { useState, useCallback } from 'react';
import { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, Header, Footer, 
        AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType, PageNumber,
        LevelFormat } from 'docx';

// Table styling constants
const tableBorder = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const cellBorders = { top: tableBorder, bottom: tableBorder, left: tableBorder, right: tableBorder };
const headerShading = { fill: "2B579A", type: ShadingType.CLEAR };
const altRowShading = { fill: "F5F5F5", type: ShadingType.CLEAR };

// Helper functions for table cells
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

// Transformation descriptions mapping
const getTransformationDescription = (name) => {
  const descriptions = {
    "parse1": "Parses JSON field into structured columns",
    "flatten1": "Flattens parsed JSON array into individual rows",
    "select1": "Selects and maps relevant columns",
    "fixHours": "Converts hour strings to float, handling comma decimals",
    "joinOnUser": "Joins with users table to get User_Id",
    "joinOnAccount": "Joins with accounts table to get Account_Id",
    "keepUserId": "Selects columns after user and account joins",
    "joinOnProject": "Joins with projects table for project matching",
    "projectIdIsNull": "Filters rows where project ID is null",
    "projectIdIsNotNull": "Filters rows where project ID is not null",
    "select2": "Selects columns for null project ID rows",
    "joinOnProjectForNull": "Joins null project rows with projects",
    "unionNullsAndNotNulls": "Unions null and non-null project rows",
    "convertToDate": "Converts date strings to date type",
    "pivotColumns": "Selects columns for pivot operation",
    "selectMonday": "Selects Monday data",
    "selectTuesday": "Selects Tuesday data",
    "selectWednesday": "Selects Wednesday data",
    "selectThursday": "Selects Thursday data",
    "selectFriday": "Selects Friday data",
    "startWeekPlus1": "Adds 1 day offset",
    "startWeekPlus2": "Adds 2 days offset",
    "startWeekPlus3": "Adds 3 days offset",
    "startWeekPlus4": "Adds 4 days offset",
    "unionWithThursday": "Unions with Thursday rows",
    "unionWithWednesday": "Unions with Wednesday rows",
    "unionWithTuesday": "Unions with Tuesday rows",
    "unionWithMonday": "Unions with Monday rows",
    "hoursAbove0": "Filters rows where Hours > 0",
    "windowFirstDay": "Window function for first day calculation",
    "deriveCommentDate": "Derives comment date field",
    "surrogateKey1": "Generates surrogate key"
  };
  return descriptions[name] || "Custom transformation";
};

function App() {
  const [jsonData, setJsonData] = useState(null);
  const [jsonError, setJsonError] = useState("");
  const [generating, setGenerating] = useState(false);
  const [activeTab, setActiveTab] = useState("upload");
  const [dragActive, setDragActive] = useState(false);
  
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
    downstreamDeps: ""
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
        } else {
          setJsonData(parsed);
          setJsonError("");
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

      // Create sources table
      const sourcesTableRows = [
        new TableRow({
          tableHeader: true,
          children: [
            createHeaderCell("Source Name", 3120),
            createHeaderCell("Dataset Reference", 3120),
            createHeaderCell("Type", 3120)
          ]
        })
      ];
      sources.forEach((source, index) => {
        sourcesTableRows.push(new TableRow({
          children: [
            createDataCell(source.name, 3120, index % 2 === 1),
            createDataCell(source.dataset?.referenceName || "", 3120, index % 2 === 1),
            createDataCell(source.dataset?.type || "", 3120, index % 2 === 1)
          ]
        }));
      });

      // Create sinks table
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

      // Create transformations table
      const transformTableRows = [
        new TableRow({
          tableHeader: true,
          children: [
            createHeaderCell("#", 720),
            createHeaderCell("Transformation Name", 4320),
            createHeaderCell("Description", 4320)
          ]
        })
      ];
      transformations.forEach((t, index) => {
        transformTableRows.push(new TableRow({
          children: [
            createDataCell((index + 1).toString(), 720, index % 2 === 1),
            createDataCell(t.name, 4320, index % 2 === 1),
            createDataCell(getTransformationDescription(t.name), 4320, index % 2 === 1)
          ]
        }));
      });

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
              paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1 } }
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
            // Title
            new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun("ETL Pipeline Documentation")] }),
            new Paragraph({ 
              alignment: AlignmentType.CENTER,
              spacing: { after: 480 },
              children: [new TextRun({ text: pipelineName, size: 28, color: "666666", font: "Arial" })]
            }),

            // Section 1: Document Control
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
                  createHeaderCell("Version", 1560),
                  createHeaderCell("Date", 1560),
                  createHeaderCell("Author", 2340),
                  createHeaderCell("Changes", 3900)
                ]}),
                new TableRow({ children: [
                  createDataCell(formData.version, 1560),
                  createDataCell(formData.creationDate, 1560),
                  createDataCell(formData.author, 2340),
                  createDataCell("Initial version", 3900)
                ]})
              ]
            }),
            new Paragraph({ children: [] }),

            // Section 2: Overview
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("2. Pipeline Overview")] }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("2.1 Purpose")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: formData.purpose || "[Purpose not specified]", size: 22, font: "Arial", italics: !formData.purpose })]
            }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("2.2 Business Context")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: formData.businessContext || "[Business context not specified]", size: 22, font: "Arial", italics: !formData.businessContext })]
            }),

            // Section 3: Sources
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("3. Data Sources")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: `This pipeline reads from ${sources.length} data source(s):`, size: 22, font: "Arial" })]
            }),
            new Table({ columnWidths: [3120, 3120, 3120], rows: sourcesTableRows }),
            new Paragraph({ children: [] }),

            // Section 4: Sinks
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("4. Data Sinks (Destinations)")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: `This pipeline writes to ${sinks.length} destination(s):`, size: 22, font: "Arial" })]
            }),
            new Table({ columnWidths: [3120, 3120, 3120], rows: sinksTableRows }),
            new Paragraph({ children: [] }),

            // Section 5: Transformations
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("5. Transformations")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: `This pipeline contains ${transformations.length} transformation(s):`, size: 22, font: "Arial" })]
            }),
            new Table({ columnWidths: [720, 4320, 4320], rows: transformTableRows }),
            new Paragraph({ children: [] }),

            // Section 6: Dependencies
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("6. Dependencies")] }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("6.1 Upstream Dependencies")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: formData.upstreamDeps || "[Not specified]", size: 22, font: "Arial", italics: !formData.upstreamDeps })]
            }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("6.2 Downstream Dependencies")] }),
            new Paragraph({ 
              spacing: { after: 120 },
              children: [new TextRun({ text: formData.downstreamDeps || "[Not specified]", size: 22, font: "Arial", italics: !formData.downstreamDeps })]
            }),

            // Section 7: Scheduling
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("7. Scheduling & Execution")] }),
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

            // Section 8: Change Management
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("8. Change Management")] }),
            new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun("8.1 Versioning Strategy")] }),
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

            // Section 9: Contacts
            new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("9. Contact Information")] }),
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

  const tabs = [
    { id: "upload", label: "1. Upload JSON", icon: "📁" },
    { id: "info", label: "2. Document Info", icon: "📋" },
    { id: "pipeline", label: "3. Pipeline Details", icon: "🔧" },
    { id: "schedule", label: "4. Scheduling", icon: "⏰" },
    { id: "contacts", label: "5. Contacts", icon: "👥" },
    { id: "generate", label: "6. Generate", icon: "✨" }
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
            <div 
              className="h-full bg-blue-600 transition-all duration-300 ease-out"
              style={{ width: `${progress}%` }}
            />
          </div>
        </div>

        {/* Tabs */}
        <div className="flex flex-wrap gap-2 mb-6">
          {tabs.map((tab, index) => (
            <button
              key={tab.id}
              onClick={() => setActiveTab(tab.id)}
              className={`flex items-center gap-2 px-4 py-2 rounded-lg text-sm font-medium transition-all duration-200 ${
                activeTab === tab.id 
                  ? 'bg-blue-600 text-white shadow-md' 
                  : index < currentTabIndex
                    ? 'bg-green-100 text-green-700 hover:bg-green-200'
                    : 'bg-white text-gray-600 hover:bg-gray-50 shadow-sm'
              }`}
            >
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
              
              <div 
                className={`border-2 border-dashed rounded-xl p-10 text-center transition-colors ${
                  dragActive ? 'border-blue-500 bg-blue-50' : 'border-gray-300 hover:border-gray-400'
                }`}
                onDragEnter={handleDrag}
                onDragLeave={handleDrag}
                onDragOver={handleDrag}
                onDrop={handleDrop}
              >
                <input
                  type="file"
                  accept=".json"
                  onChange={handleFileUpload}
                  className="hidden"
                  id="json-upload"
                />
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
                  <div>
                    <p className="font-medium">Error loading file</p>
                    <p className="text-sm">{jsonError}</p>
                  </div>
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
                          <p className="text-2xl font-bold text-blue-600">{jsonData.properties?.typeProperties?.sources?.length || 0}</p>
                          <p className="text-xs text-gray-500">Sources</p>
                        </div>
                        <div className="bg-white rounded-lg p-3 text-center">
                          <p className="text-2xl font-bold text-purple-600">{jsonData.properties?.typeProperties?.transformations?.length || 0}</p>
                          <p className="text-xs text-gray-500">Transformations</p>
                        </div>
                        <div className="bg-white rounded-lg p-3 text-center">
                          <p className="text-2xl font-bold text-green-600">{jsonData.properties?.typeProperties?.sinks?.length || 0}</p>
                          <p className="text-xs text-gray-500">Sinks</p>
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
                  <input
                    type="text"
                    value={formData.author}
                    onChange={(e) => handleInputChange('author', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow"
                    placeholder="Your full name"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Department / Team</label>
                  <input
                    type="text"
                    value={formData.department}
                    onChange={(e) => handleInputChange('department', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow"
                    placeholder="e.g., Data Engineering"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Creation Date</label>
                  <input
                    type="date"
                    value={formData.creationDate}
                    onChange={(e) => handleInputChange('creationDate', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Version</label>
                  <input
                    type="text"
                    value={formData.version}
                    onChange={(e) => handleInputChange('version', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow"
                    placeholder="1.0.0"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Environment</label>
                  <select
                    value={formData.environment}
                    onChange={(e) => handleInputChange('environment', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow"
                  >
                    <option>Development</option>
                    <option>Staging</option>
                    <option>Production</option>
                  </select>
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Status</label>
                  <select
                    value={formData.status}
                    onChange={(e) => handleInputChange('status', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow"
                  >
                    <option>Active</option>
                    <option>Under Review</option>
                    <option>Deprecated</option>
                  </select>
                </div>
              </div>
            </div>
          )}

          {/* Tab 3: Pipeline Details */}
          {activeTab === "pipeline" && (
            <div>
              <h2 className="text-xl font-semibold text-gray-800 mb-4">Pipeline Details</h2>
              <p className="text-gray-600 mb-6">Describe the purpose and context of this pipeline.</p>
              
              <div className="space-y-5">
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Purpose / Description</label>
                  <textarea
                    value={formData.purpose}
                    onChange={(e) => handleInputChange('purpose', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-3 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow h-28 resize-none"
                    placeholder="What does this pipeline do? What problem does it solve?"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Business Context</label>
                  <textarea
                    value={formData.businessContext}
                    onChange={(e) => handleInputChange('businessContext', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-3 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow h-28 resize-none"
                    placeholder="Why was this pipeline created? Who are the stakeholders?"
                  />
                </div>
                <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">Upstream Dependencies</label>
                    <textarea
                      value={formData.upstreamDeps}
                      onChange={(e) => handleInputChange('upstreamDeps', e.target.value)}
                      className="w-full border border-gray-300 rounded-lg px-4 py-3 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow h-24 resize-none"
                      placeholder="Tables, pipelines, or systems this depends on..."
                    />
                  </div>
                  <div>
                    <label className="block text-sm font-medium text-gray-700 mb-1">Downstream Dependencies</label>
                    <textarea
                      value={formData.downstreamDeps}
                      onChange={(e) => handleInputChange('downstreamDeps', e.target.value)}
                      className="w-full border border-gray-300 rounded-lg px-4 py-3 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow h-24 resize-none"
                      placeholder="Reports, dashboards, or systems that use this data..."
                    />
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
                  <select
                    value={formData.schedule}
                    onChange={(e) => handleInputChange('schedule', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow"
                  >
                    <option value="">Select frequency...</option>
                    <option>Every 15 minutes</option>
                    <option>Hourly</option>
                    <option>Daily</option>
                    <option>Weekly</option>
                    <option>Monthly</option>
                    <option>On-demand</option>
                  </select>
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Execution Time</label>
                  <input
                    type="text"
                    value={formData.scheduleTime}
                    onChange={(e) => handleInputChange('scheduleTime', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow"
                    placeholder="e.g., 06:00 UTC"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Timeout</label>
                  <input
                    type="text"
                    value={formData.timeout}
                    onChange={(e) => handleInputChange('timeout', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow"
                    placeholder="e.g., 2 hours"
                  />
                </div>
                <div>
                  <label className="block text-sm font-medium text-gray-700 mb-1">Retry Policy</label>
                  <input
                    type="text"
                    value={formData.retryPolicy}
                    onChange={(e) => handleInputChange('retryPolicy', e.target.value)}
                    className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow"
                    placeholder="e.g., 3 retries with 10 min interval"
                  />
                </div>
              </div>
            </div>
          )}

          {/* Tab 5: Contacts */}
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
                      <input
                        type="text"
                        value={formData[name]}
                        onChange={(e) => handleInputChange(name, e.target.value)}
                        className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow bg-white"
                        placeholder="Name"
                      />
                      <input
                        type="email"
                        value={formData[email]}
                        onChange={(e) => handleInputChange(email, e.target.value)}
                        className="w-full border border-gray-300 rounded-lg px-4 py-2.5 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 transition-shadow bg-white"
                        placeholder="email@company.com"
                      />
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Tab 6: Generate */}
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
                      <button 
                        onClick={() => setActiveTab("upload")}
                        className="mt-3 text-sm text-yellow-700 underline hover:text-yellow-800"
                      >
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
                      <div>
                        <p className="text-gray-500">Pipeline</p>
                        <p className="font-medium font-mono">{jsonData.name}</p>
                      </div>
                      <div>
                        <p className="text-gray-500">Author</p>
                        <p className="font-medium">{formData.author || <span className="text-gray-400 italic">Not set</span>}</p>
                      </div>
                      <div>
                        <p className="text-gray-500">Version</p>
                        <p className="font-medium">{formData.version}</p>
                      </div>
                      <div>
                        <p className="text-gray-500">Environment</p>
                        <p className="font-medium">{formData.environment}</p>
                      </div>
                      <div>
                        <p className="text-gray-500">Status</p>
                        <p className="font-medium">{formData.status}</p>
                      </div>
                      <div>
                        <p className="text-gray-500">Date</p>
                        <p className="font-medium">{formData.creationDate}</p>
                      </div>
                    </div>
                    
                    <hr className="my-4 border-gray-200" />
                    
                    <div className="grid grid-cols-3 gap-4 text-center">
                      <div>
                        <p className="text-2xl font-bold text-blue-600">{jsonData.properties?.typeProperties?.sources?.length || 0}</p>
                        <p className="text-xs text-gray-500">Sources</p>
                      </div>
                      <div>
                        <p className="text-2xl font-bold text-purple-600">{jsonData.properties?.typeProperties?.transformations?.length || 0}</p>
                        <p className="text-xs text-gray-500">Transformations</p>
                      </div>
                      <div>
                        <p className="text-2xl font-bold text-green-600">{jsonData.properties?.typeProperties?.sinks?.length || 0}</p>
                        <p className="text-xs text-gray-500">Sinks</p>
                      </div>
                    </div>
                  </div>
                  
                  <button
                    onClick={generateDocument}
                    disabled={generating}
                    className={`w-full py-4 px-6 rounded-xl font-semibold text-white text-lg transition-all duration-200 flex items-center justify-center gap-2 ${
                      generating 
                        ? 'bg-gray-400 cursor-not-allowed' 
                        : 'bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-700 hover:to-indigo-700 shadow-lg hover:shadow-xl'
                    }`}
                  >
                    {generating ? (
                      <>
                        <svg className="animate-spin h-5 w-5" viewBox="0 0 24 24">
                          <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" fill="none" />
                          <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z" />
                        </svg>
                        Generating...
                      </>
                    ) : (
                      <>
                        <span>📥</span>
                        Generate & Download DOCX
                      </>
                    )}
                  </button>
                </div>
              )}
            </div>
          )}

          {/* Navigation */}
          <div className="flex justify-between mt-8 pt-6 border-t border-gray-200">
            <button
              onClick={() => {
                const i = tabs.findIndex(t => t.id === activeTab);
                if (i > 0) setActiveTab(tabs[i - 1].id);
              }}
              disabled={activeTab === "upload"}
              className={`flex items-center gap-2 px-5 py-2.5 rounded-lg font-medium transition-all ${
                activeTab === "upload" 
                  ? 'text-gray-300 cursor-not-allowed' 
                  : 'text-gray-600 hover:bg-gray-100'
              }`}
            >
              ← Previous
            </button>
            <button
              onClick={() => {
                const i = tabs.findIndex(t => t.id === activeTab);
                if (i < tabs.length - 1) setActiveTab(tabs[i + 1].id);
              }}
              disabled={activeTab === "generate"}
              className={`flex items-center gap-2 px-5 py-2.5 rounded-lg font-medium transition-all ${
                activeTab === "generate" 
                  ? 'text-gray-300 cursor-not-allowed' 
                  : 'text-blue-600 hover:bg-blue-50'
              }`}
            >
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
