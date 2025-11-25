import { IExecuteFunctions } from 'n8n-workflow';
import { Excel } from '../Excel.node';
import xlsx from 'xlsx';

// Mock helper to create a simple Excel workbook
function createMockWorkbook(sheetName: string, data: any[]): string {
	const wb = xlsx.utils.book_new();
	const ws = xlsx.utils.json_to_sheet(data);
	xlsx.utils.book_append_sheet(wb, ws, sheetName);
	const buffer = xlsx.write(wb, { type: 'buffer' });
	return buffer.toString('base64');
}

// Mock IExecuteFunctions
function createMockExecuteFunctions(
	operation: string,
	parameters: Record<string, any>,
	binaryData: string,
): IExecuteFunctions {
	return {
		getInputData: jest.fn().mockReturnValue([
			{
				json: {},
				binary: {
					data: {
						data: binaryData,
						fileName: 'test.xlsx',
						mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
					},
				},
			},
		]),
		getNodeParameter: jest.fn((paramName: string, itemIndex: number) => {
			if (paramName === 'operation') return operation;
			if (paramName === 'binaryPropertyName') return parameters.binaryPropertyName || 'data';
			return parameters[paramName];
		}),
		getNode: jest.fn().mockReturnValue({ name: 'Excel' }),
	} as unknown as IExecuteFunctions;
}

describe('Excel Node - Column Operations', () => {
	let excelNode: Excel;

	beforeEach(() => {
		excelNode = new Excel();
	});

	describe('Add Column', () => {
		it('should add a new column to the end of the sheet', async () => {
			const initialData = [
				{ name: 'John', age: 30 },
				{ name: 'Jane', age: 25 },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'addColumn',
				{
					targetSheetName: 'Sheet1',
					columnName: 'status',
					columnValues: ['Active', 'Inactive'],
					columnPosition: -1,
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			expect(result).toHaveLength(1);
			expect(result[0]).toHaveLength(1);
			expect(result[0][0].binary).toBeDefined();

			// Verify the output
			const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
			const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
			const sheet = workbook.Sheets['Sheet1'];
			const data = xlsx.utils.sheet_to_json(sheet);

			expect(data).toHaveLength(2);
			expect(data[0]).toHaveProperty('status', 'Active');
			expect(data[1]).toHaveProperty('status', 'Inactive');
		});

		it('should add a column at a specific position', async () => {
			const initialData = [
				{ name: 'John', age: 30 },
				{ name: 'Jane', age: 25 },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'addColumn',
				{
					targetSheetName: 'Sheet1',
					columnName: 'id',
					columnValues: [1, 2],
					columnPosition: 0,
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
			const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
			const sheet = workbook.Sheets['Sheet1'];
			const data = xlsx.utils.sheet_to_json(sheet);

			// Check that id is the first column
			const firstRow: any = data[0];
			const keys = Object.keys(firstRow);
			expect(keys[0]).toBe('id');
		});

		it('should handle empty column values', async () => {
			const initialData = [
				{ name: 'John', age: 30 },
				{ name: 'Jane', age: 25 },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'addColumn',
				{
					targetSheetName: 'Sheet1',
					columnName: 'notes',
					columnValues: [],
					columnPosition: -1,
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
			const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
			const sheet = workbook.Sheets['Sheet1'];
			const data = xlsx.utils.sheet_to_json(sheet);

			expect(data[0]).toHaveProperty('notes', '');
			expect(data[1]).toHaveProperty('notes', '');
		});

		it('should throw error for non-existent sheet', async () => {
			const initialData = [{ name: 'John', age: 30 }];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'addColumn',
				{
					targetSheetName: 'NonExistentSheet',
					columnName: 'status',
					columnValues: ['Active'],
					columnPosition: -1,
				},
				binaryData,
			);

			await expect(excelNode.execute.call(mockFunctions)).rejects.toThrow(
				'Sheet "NonExistentSheet" not found in workbook.',
			);
		});
	});

	describe('Delete Column', () => {
		it('should delete an existing column', async () => {
			const initialData = [
				{ name: 'John', age: 30, status: 'Active' },
				{ name: 'Jane', age: 25, status: 'Inactive' },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'deleteColumn',
				{
					targetSheetName: 'Sheet1',
					columnName: 'status',
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
			const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
			const sheet = workbook.Sheets['Sheet1'];
			const data = xlsx.utils.sheet_to_json(sheet);

			expect(data[0]).not.toHaveProperty('status');
			expect(data[0]).toHaveProperty('name');
			expect(data[0]).toHaveProperty('age');
		});

		it('should handle deleting non-existent column gracefully', async () => {
			const initialData = [
				{ name: 'John', age: 30 },
				{ name: 'Jane', age: 25 },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'deleteColumn',
				{
					targetSheetName: 'Sheet1',
					columnName: 'nonExistentColumn',
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			// Should not throw error, just return the data unchanged
			expect(result).toHaveLength(1);
			expect(result[0]).toHaveLength(1);
		});
	});

	describe('Update Column', () => {
		it('should update all values in a column', async () => {
			const initialData = [
				{ name: 'John', age: 30, status: 'Pending' },
				{ name: 'Jane', age: 25, status: 'Pending' },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'updateColumn',
				{
					targetSheetName: 'Sheet1',
					columnName: 'status',
					columnValues: ['Active', 'Inactive'],
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
			const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
			const sheet = workbook.Sheets['Sheet1'];
			const data = xlsx.utils.sheet_to_json(sheet);

			expect(data[0]).toHaveProperty('status', 'Active');
			expect(data[1]).toHaveProperty('status', 'Inactive');
		});

		it('should update only specified rows when values array is shorter', async () => {
			const initialData = [
				{ name: 'John', age: 30 },
				{ name: 'Jane', age: 25 },
				{ name: 'Bob', age: 35 },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'updateColumn',
				{
					targetSheetName: 'Sheet1',
					columnName: 'age',
					columnValues: [31, 26], // Only 2 values for 3 rows
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
			const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
			const sheet = workbook.Sheets['Sheet1'];
			const data = xlsx.utils.sheet_to_json(sheet);

			expect(data[0]).toHaveProperty('age', 31);
			expect(data[1]).toHaveProperty('age', 26);
			expect(data[2]).toHaveProperty('age', 35); // Unchanged
		});
	});
});

describe('Excel Node - Row Operations', () => {
	let excelNode: Excel;

	beforeEach(() => {
		excelNode = new Excel();
	});

	describe('Add Row', () => {
		it('should add a new row at the end', async () => {
			const initialData = [
				{ name: 'John', age: 30 },
				{ name: 'Jane', age: 25 },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'addRow',
				{
					targetSheetName: 'Sheet1',
					rowData: { name: 'Bob', age: 35 },
					rowPosition: -1,
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
			const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
			const sheet = workbook.Sheets['Sheet1'];
			const data = xlsx.utils.sheet_to_json(sheet);

			expect(data).toHaveLength(3);
			expect(data[2]).toEqual({ name: 'Bob', age: 35 });
		});

		it('should insert a row at a specific position', async () => {
			const initialData = [
				{ name: 'John', age: 30 },
				{ name: 'Jane', age: 25 },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'addRow',
				{
					targetSheetName: 'Sheet1',
					rowData: { name: 'Bob', age: 35 },
					rowPosition: 1,
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
			const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
			const sheet = workbook.Sheets['Sheet1'];
			const data = xlsx.utils.sheet_to_json(sheet);

			expect(data).toHaveLength(3);
			expect(data[1]).toEqual({ name: 'Bob', age: 35 });
			expect(data[2]).toEqual({ name: 'Jane', age: 25 });
		});

		it('should add row with partial data', async () => {
			const initialData = [
				{ name: 'John', age: 30, status: 'Active' },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'addRow',
				{
					targetSheetName: 'Sheet1',
					rowData: { name: 'Jane' }, // Missing age and status
					rowPosition: -1,
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
			const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
			const sheet = workbook.Sheets['Sheet1'];
			const data = xlsx.utils.sheet_to_json(sheet);

			expect(data).toHaveLength(2);
			expect(data[1]).toHaveProperty('name', 'Jane');
		});
	});

	describe('Delete Row', () => {
		it('should delete a row at specified index', async () => {
			const initialData = [
				{ name: 'John', age: 30 },
				{ name: 'Jane', age: 25 },
				{ name: 'Bob', age: 35 },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'deleteRow',
				{
					targetSheetName: 'Sheet1',
					rowIndex: 1, // Delete Jane
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
			const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
			const sheet = workbook.Sheets['Sheet1'];
			const data = xlsx.utils.sheet_to_json(sheet);

			expect(data).toHaveLength(2);
			expect(data[0]).toEqual({ name: 'John', age: 30 });
			expect(data[1]).toEqual({ name: 'Bob', age: 35 });
		});

		it('should delete the first row', async () => {
			const initialData = [
				{ name: 'John', age: 30 },
				{ name: 'Jane', age: 25 },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'deleteRow',
				{
					targetSheetName: 'Sheet1',
					rowIndex: 0,
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
			const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
			const sheet = workbook.Sheets['Sheet1'];
			const data = xlsx.utils.sheet_to_json(sheet);

			expect(data).toHaveLength(1);
			expect(data[0]).toEqual({ name: 'Jane', age: 25 });
		});

		it('should throw error for out of bounds index', async () => {
			const initialData = [
				{ name: 'John', age: 30 },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'deleteRow',
				{
					targetSheetName: 'Sheet1',
					rowIndex: 5, // Out of bounds
				},
				binaryData,
			);

			await expect(excelNode.execute.call(mockFunctions)).rejects.toThrow(
				'Row index 5 is out of bounds',
			);
		});

		it('should throw error for negative index', async () => {
			const initialData = [
				{ name: 'John', age: 30 },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'deleteRow',
				{
					targetSheetName: 'Sheet1',
					rowIndex: -1,
				},
				binaryData,
			);

			await expect(excelNode.execute.call(mockFunctions)).rejects.toThrow(
				'Row index -1 is out of bounds',
			);
		});
	});

	describe('Update Row', () => {
		it('should update a row at specified index', async () => {
			const initialData = [
				{ name: 'John', age: 30, status: 'Pending' },
				{ name: 'Jane', age: 25, status: 'Pending' },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'updateRow',
				{
					targetSheetName: 'Sheet1',
					rowIndex: 0,
					rowData: { status: 'Active' },
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
			const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
			const sheet = workbook.Sheets['Sheet1'];
			const data = xlsx.utils.sheet_to_json(sheet);

			expect(data[0]).toEqual({ name: 'John', age: 30, status: 'Active' });
			expect(data[1]).toEqual({ name: 'Jane', age: 25, status: 'Pending' });
		});

		it('should update multiple fields in a row', async () => {
			const initialData = [
				{ name: 'John', age: 30, status: 'Pending' },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'updateRow',
				{
					targetSheetName: 'Sheet1',
					rowIndex: 0,
					rowData: { age: 31, status: 'Active' },
				},
				binaryData,
			);

			const result = await excelNode.execute.call(mockFunctions);

			const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
			const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
			const sheet = workbook.Sheets['Sheet1'];
			const data = xlsx.utils.sheet_to_json(sheet);

			expect(data[0]).toEqual({ name: 'John', age: 31, status: 'Active' });
		});

		it('should throw error for out of bounds index', async () => {
			const initialData = [
				{ name: 'John', age: 30 },
			];
			const binaryData = createMockWorkbook('Sheet1', initialData);

			const mockFunctions = createMockExecuteFunctions(
				'updateRow',
				{
					targetSheetName: 'Sheet1',
					rowIndex: 10,
					rowData: { age: 31 },
				},
				binaryData,
			);

			await expect(excelNode.execute.call(mockFunctions)).rejects.toThrow(
				'Row index 10 is out of bounds',
			);
		});
	});
});

describe('Excel Node - Edge Cases', () => {
	let excelNode: Excel;

	beforeEach(() => {
		excelNode = new Excel();
	});

	it('should handle empty sheet', async () => {
		const binaryData = createMockWorkbook('Sheet1', []);

		const mockFunctions = createMockExecuteFunctions(
			'addRow',
			{
				targetSheetName: 'Sheet1',
				rowData: { name: 'John', age: 30 },
				rowPosition: -1,
			},
			binaryData,
		);

		const result = await excelNode.execute.call(mockFunctions);

		const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
		const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
		const sheet = workbook.Sheets['Sheet1'];
		const data = xlsx.utils.sheet_to_json(sheet);

		expect(data).toHaveLength(1);
		expect(data[0]).toEqual({ name: 'John', age: 30 });
	});

	it('should handle special characters in column names', async () => {
		const initialData = [
			{ name: 'John', age: 30 },
		];
		const binaryData = createMockWorkbook('Sheet1', initialData);

		const mockFunctions = createMockExecuteFunctions(
			'addColumn',
			{
				targetSheetName: 'Sheet1',
				columnName: 'Email Address (Primary)',
				columnValues: ['john@example.com'],
				columnPosition: -1,
			},
			binaryData,
		);

		const result = await excelNode.execute.call(mockFunctions);

		const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
		const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
		const sheet = workbook.Sheets['Sheet1'];
		const data = xlsx.utils.sheet_to_json(sheet);

		expect(data[0]).toHaveProperty('Email Address (Primary)', 'john@example.com');
	});

	it('should handle numeric column names', async () => {
		const initialData = [
			{ name: 'John', age: 30 },
		];
		const binaryData = createMockWorkbook('Sheet1', initialData);

		const mockFunctions = createMockExecuteFunctions(
			'addColumn',
			{
				targetSheetName: 'Sheet1',
				columnName: '2024',
				columnValues: [100],
				columnPosition: -1,
			},
			binaryData,
		);

		const result = await excelNode.execute.call(mockFunctions);

		const outputBuffer = Buffer.from(result[0][0].binary!.data.data, 'base64');
		const workbook = xlsx.read(outputBuffer, { type: 'buffer' });
		const sheet = workbook.Sheets['Sheet1'];
		const data = xlsx.utils.sheet_to_json(sheet);

		expect(data[0]).toHaveProperty('2024', 100);
	});
});
