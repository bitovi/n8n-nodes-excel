module.exports = {
  preset: 'ts-jest',
  testEnvironment: 'node',
  roots: ['<rootDir>/nodes'],
  testMatch: ['**/__tests__/**/*.ts', '**/?(*.)+(spec|test).ts'],
  transform: {
    '^.+\\.ts$': ['ts-jest', {
      tsconfig: {
        esModuleInterop: true,
      },
    }],
  },
  collectCoverageFrom: [
    'nodes/**/*.ts',
    '!nodes/**/*.node.ts',
    '!nodes/**/__tests__/**',
  ],
  moduleFileExtensions: ['ts', 'js', 'json'],
};
