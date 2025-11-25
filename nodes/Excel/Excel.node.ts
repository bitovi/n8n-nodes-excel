import {
	NodeOperationError,
	type IExecuteFunctions,
	type INodeExecutionData,
	type INodeType,
	type INodeTypeDescription,
} from 'n8n-workflow';
import xlsx from 'xlsx';

enum Action {
	ADD_SHEET = 'addSheet',
	DELETE_SHEET = 'deleteSheet',
	LIST_SHEETS = 'listSheets',
	ADD_COLUMN = 'addColumn',
	DELETE_COLUMN = 'deleteColumn',
	UPDATE_COLUMN = 'updateColumn',
	ADD_ROW = 'addRow',
	DELETE_ROW = 'deleteRow',
	UPDATE_ROW = 'updateRow',
}
export class Excel implements INodeType {
	description: INodeTypeDescription = {
		displayName: 'Excel',
		icon: 'file:excel.svg',
		name: 'excel',
		group: ['transform'],
		version: 1,
		subtitle: '={{ $parameter["operation"] }}',
		description: 'Excel Node',
		defaults: {
			name: 'Excel',
		},
		inputs: ['main'],
		outputs: ['main'],
		properties: [
			{
				displayName: 'Operation',
				name: 'operation',
				type: 'options',
				noDataExpression: true,
				options: [
					{
						name: 'Add Sheet',
						value: Action.ADD_SHEET,
					},
					{
						name: 'Delete Sheet',
						value: Action.DELETE_SHEET,
					},
					{
						name: 'List Sheets',
						value: Action.LIST_SHEETS,
					},
					{
						name: 'Add Column',
						value: Action.ADD_COLUMN,
					},
					{
						name: 'Delete Column',
						value: Action.DELETE_COLUMN,
					},
					{
						name: 'Update Column',
						value: Action.UPDATE_COLUMN,
					},
					{
						name: 'Add Row',
						value: Action.ADD_ROW,
					},
					{
						name: 'Delete Row',
						value: Action.DELETE_ROW,
					},
					{
						name: 'Update Row',
						value: Action.UPDATE_ROW,
					},
				],
				default: 'listSheets',
			},
			{
				displayName: 'Binary Property Name',
				name: 'binaryPropertyName',
				type: 'string',
				noDataExpression: false,
				default: 'data',
			},
			{
				displayName: 'Sheet Name',
				name: 'sheetName',
				type: 'string',
				noDataExpression: false,
				required: true,
				default: '',
				displayOptions: {
					show: {
						operation: [Action.ADD_SHEET, Action.DELETE_SHEET],
					},
				},
			},
			{
				displayName: 'Sheet Contents',
				name: 'sheetContents',
				type: 'json',
				noDataExpression: false,
				required: true,
				default: '[]',
				displayOptions: {
					show: {
						operation: [Action.ADD_SHEET],
					},
				},
			},
			{
				displayName: 'Include Hidden Sheets',
				name: 'includeHiddenSheets',
				type: 'boolean',
				noDataExpression: false,
				default: false,
				displayOptions: {
					show: {
						operation: [Action.LIST_SHEETS],
					},
				},
			},
			// Parameters for column and row operations
			{
				displayName: 'Target Sheet Name',
				name: 'targetSheetName',
				type: 'string',
				noDataExpression: false,
				required: true,
				default: '',
				description: 'Name of the sheet to perform the operation on',
				displayOptions: {
					show: {
						operation: [
							Action.ADD_COLUMN,
							Action.DELETE_COLUMN,
							Action.UPDATE_COLUMN,
							Action.ADD_ROW,
							Action.DELETE_ROW,
							Action.UPDATE_ROW,
						],
					},
				},
			},
			{
				displayName: 'Column Name',
				name: 'columnName',
				type: 'string',
				noDataExpression: false,
				required: true,
				default: '',
				description: 'Name of the column to add, delete, or update',
				displayOptions: {
					show: {
						operation: [Action.ADD_COLUMN, Action.DELETE_COLUMN, Action.UPDATE_COLUMN],
					},
				},
			},
			{
				displayName: 'Column Values',
				name: 'columnValues',
				type: 'json',
				noDataExpression: false,
				required: true,
				default: '[]',
				description: 'Array of values for the column (one per row)',
				displayOptions: {
					show: {
						operation: [Action.ADD_COLUMN, Action.UPDATE_COLUMN],
					},
				},
			},
			{
				displayName: 'Column Position',
				name: 'columnPosition',
				type: 'number',
				noDataExpression: false,
				default: -1,
				description: 'Position to insert the column (0-based index, -1 for end)',
				displayOptions: {
					show: {
						operation: [Action.ADD_COLUMN],
					},
				},
			},
			{
				displayName: 'Row Index',
				name: 'rowIndex',
				type: 'number',
				noDataExpression: false,
				required: true,
				default: 0,
				description: 'Index of the row to delete or update (0-based, excluding header)',
				displayOptions: {
					show: {
						operation: [Action.DELETE_ROW, Action.UPDATE_ROW],
					},
				},
			},
			{
				displayName: 'Row Data',
				name: 'rowData',
				type: 'json',
				noDataExpression: false,
				required: true,
				default: '{}',
				description: 'Object containing the row data (key-value pairs)',
				displayOptions: {
					show: {
						operation: [Action.ADD_ROW, Action.UPDATE_ROW],
					},
				},
			},
			{
				displayName: 'Row Position',
				name: 'rowPosition',
				type: 'number',
				noDataExpression: false,
				default: -1,
				description: 'Position to insert the row (0-based index, -1 for end)',
				displayOptions: {
					show: {
						operation: [Action.ADD_ROW],
					},
				},
			},
		],
	};

	async execute(this: IExecuteFunctions): Promise<INodeExecutionData[][]> {
		const items = this.getInputData();

		const returnData: INodeExecutionData[] = [];

		for (let i = 0; i < items.length; i++) {
			const operation = this.getNodeParameter('operation', i) as Action;
			const binaryPropertyName = this.getNodeParameter('binaryPropertyName', i) as string;

			const binary = items[i].binary?.[binaryPropertyName];

			if (!binary) {
				throw new NodeOperationError(
					this.getNode(),
					`Binary property "${binaryPropertyName}" not found.`,
				);
			}

			const { data: binaryData, fileName, mimeType } = binary;
			const workbook = xlsx.read(Buffer.from(binaryData, 'base64'), { type: 'buffer' });

			switch (operation) {
				case Action.ADD_SHEET: {
					const sheetName = this.getNodeParameter('sheetName', i) as string;
					const sheetContents = this.getNodeParameter('sheetContents', i) as Record<string, any>[];

					xlsx.utils.book_append_sheet(workbook, xlsx.utils.json_to_sheet(sheetContents), sheetName);

					returnData.push({
						json: {},
						binary: {
							[binaryPropertyName]: {
								data: xlsx.write(workbook, { type: 'buffer' }).toString('base64'),
								mimeType,
								fileName,
							},
						},
					});

					break;
				}
				case Action.DELETE_SHEET: {
					const sheetName = this.getNodeParameter('sheetName', i) as string;

					workbook.SheetNames = workbook.SheetNames.filter(name => name !== sheetName);
					delete workbook.Sheets[sheetName];

					returnData.push({
						json: {},
						binary: {
							[binaryPropertyName]: {
								data: xlsx.write(workbook, { type: 'buffer' }).toString('base64'),
								mimeType,
								fileName,
							},
						},
					});

					break;
				}
				case Action.LIST_SHEETS: {
					const includeHiddenSheets = this.getNodeParameter('includeHiddenSheets', i) as boolean;

					const visibleSheetNames = includeHiddenSheets
						? workbook.SheetNames
						: workbook.SheetNames.filter(
								(sheetName) =>
									!workbook.Workbook?.Sheets?.find(({ name }) => name === sheetName)?.Hidden,
							);

					returnData.push({
						json: {
							sheetNames: visibleSheetNames,
						},
					});

					break;
				}
				case Action.ADD_COLUMN: {
					const targetSheetName = this.getNodeParameter('targetSheetName', i) as string;
					const columnName = this.getNodeParameter('columnName', i) as string;
					const columnValues = this.getNodeParameter('columnValues', i) as any[];
					const columnPosition = this.getNodeParameter('columnPosition', i) as number;

					const sheet = workbook.Sheets[targetSheetName];
					if (!sheet) {
						throw new NodeOperationError(
							this.getNode(),
							`Sheet "${targetSheetName}" not found in workbook.`,
						);
					}

					// Convert sheet to JSON
					const data = xlsx.utils.sheet_to_json(sheet);

					// Add column to each row
					data.forEach((row: any, index: number) => {
						row[columnName] = columnValues[index] !== undefined ? columnValues[index] : '';
					});

					// If columnPosition is specified and valid, reorder columns
					if (columnPosition >= 0) {
						const reorderedData = data.map((row: any) => {
							const keys = Object.keys(row);
							const columnIndex = keys.indexOf(columnName);
							if (columnIndex !== -1) {
								keys.splice(columnIndex, 1);
								keys.splice(columnPosition, 0, columnName);
							}
							const reorderedRow: any = {};
							keys.forEach(key => {
								reorderedRow[key] = row[key];
							});
							return reorderedRow;
						});
						workbook.Sheets[targetSheetName] = xlsx.utils.json_to_sheet(reorderedData);
					} else {
						workbook.Sheets[targetSheetName] = xlsx.utils.json_to_sheet(data);
					}

					returnData.push({
						json: {},
						binary: {
							[binaryPropertyName]: {
								data: xlsx.write(workbook, { type: 'buffer' }).toString('base64'),
								mimeType,
								fileName,
							},
						},
					});

					break;
				}
				case Action.DELETE_COLUMN: {
					const targetSheetName = this.getNodeParameter('targetSheetName', i) as string;
					const columnName = this.getNodeParameter('columnName', i) as string;

					const sheet = workbook.Sheets[targetSheetName];
					if (!sheet) {
						throw new NodeOperationError(
							this.getNode(),
							`Sheet "${targetSheetName}" not found in workbook.`,
						);
					}

					// Convert sheet to JSON
					const data = xlsx.utils.sheet_to_json(sheet);

					// Remove column from each row
					data.forEach((row: any) => {
						delete row[columnName];
					});

					workbook.Sheets[targetSheetName] = xlsx.utils.json_to_sheet(data);

					returnData.push({
						json: {},
						binary: {
							[binaryPropertyName]: {
								data: xlsx.write(workbook, { type: 'buffer' }).toString('base64'),
								mimeType,
								fileName,
							},
						},
					});

					break;
				}
				case Action.UPDATE_COLUMN: {
					const targetSheetName = this.getNodeParameter('targetSheetName', i) as string;
					const columnName = this.getNodeParameter('columnName', i) as string;
					const columnValues = this.getNodeParameter('columnValues', i) as any[];

					const sheet = workbook.Sheets[targetSheetName];
					if (!sheet) {
						throw new NodeOperationError(
							this.getNode(),
							`Sheet "${targetSheetName}" not found in workbook.`,
						);
					}

					// Convert sheet to JSON
					const data = xlsx.utils.sheet_to_json(sheet);

					// Update column values
					data.forEach((row: any, index: number) => {
						if (columnValues[index] !== undefined) {
							row[columnName] = columnValues[index];
						}
					});

					workbook.Sheets[targetSheetName] = xlsx.utils.json_to_sheet(data);

					returnData.push({
						json: {},
						binary: {
							[binaryPropertyName]: {
								data: xlsx.write(workbook, { type: 'buffer' }).toString('base64'),
								mimeType,
								fileName,
							},
						},
					});

					break;
				}
				case Action.ADD_ROW: {
					const targetSheetName = this.getNodeParameter('targetSheetName', i) as string;
					const rowData = this.getNodeParameter('rowData', i) as Record<string, any>;
					const rowPosition = this.getNodeParameter('rowPosition', i) as number;

					const sheet = workbook.Sheets[targetSheetName];
					if (!sheet) {
						throw new NodeOperationError(
							this.getNode(),
							`Sheet "${targetSheetName}" not found in workbook.`,
						);
					}

					// Convert sheet to JSON
					const data = xlsx.utils.sheet_to_json(sheet);

					// Add row at specified position
					if (rowPosition >= 0 && rowPosition < data.length) {
						data.splice(rowPosition, 0, rowData);
					} else {
						data.push(rowData);
					}

					workbook.Sheets[targetSheetName] = xlsx.utils.json_to_sheet(data);

					returnData.push({
						json: {},
						binary: {
							[binaryPropertyName]: {
								data: xlsx.write(workbook, { type: 'buffer' }).toString('base64'),
								mimeType,
								fileName,
							},
						},
					});

					break;
				}
				case Action.DELETE_ROW: {
					const targetSheetName = this.getNodeParameter('targetSheetName', i) as string;
					const rowIndex = this.getNodeParameter('rowIndex', i) as number;

					const sheet = workbook.Sheets[targetSheetName];
					if (!sheet) {
						throw new NodeOperationError(
							this.getNode(),
							`Sheet "${targetSheetName}" not found in workbook.`,
						);
					}

					// Convert sheet to JSON
					const data = xlsx.utils.sheet_to_json(sheet);

					// Delete row at specified index
					if (rowIndex >= 0 && rowIndex < data.length) {
						data.splice(rowIndex, 1);
					} else {
						throw new NodeOperationError(
							this.getNode(),
							`Row index ${rowIndex} is out of bounds. Sheet has ${data.length} rows.`,
						);
					}

					workbook.Sheets[targetSheetName] = xlsx.utils.json_to_sheet(data);

					returnData.push({
						json: {},
						binary: {
							[binaryPropertyName]: {
								data: xlsx.write(workbook, { type: 'buffer' }).toString('base64'),
								mimeType,
								fileName,
							},
						},
					});

					break;
				}
				case Action.UPDATE_ROW: {
					const targetSheetName = this.getNodeParameter('targetSheetName', i) as string;
					const rowIndex = this.getNodeParameter('rowIndex', i) as number;
					const rowData = this.getNodeParameter('rowData', i) as Record<string, any>;

					const sheet = workbook.Sheets[targetSheetName];
					if (!sheet) {
						throw new NodeOperationError(
							this.getNode(),
							`Sheet "${targetSheetName}" not found in workbook.`,
						);
					}

					// Convert sheet to JSON
					const data = xlsx.utils.sheet_to_json(sheet);

					// Update row at specified index
					if (rowIndex >= 0 && rowIndex < data.length) {
						data[rowIndex] = { ...(data[rowIndex] as Record<string, any>), ...rowData };
					} else {
						throw new NodeOperationError(
							this.getNode(),
							`Row index ${rowIndex} is out of bounds. Sheet has ${data.length} rows.`,
						);
					}

					workbook.Sheets[targetSheetName] = xlsx.utils.json_to_sheet(data);

					returnData.push({
						json: {},
						binary: {
							[binaryPropertyName]: {
								data: xlsx.write(workbook, { type: 'buffer' }).toString('base64'),
								mimeType,
								fileName,
							},
						},
					});

					break;
				}
				default: {
					// Do nothing
				}
			}
		}

		return [returnData];
	}
}
