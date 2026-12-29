const testXformHelper = require('../test-xform-helper');

const DataValidationsXform = verquire(
  'xlsx/xform/sheet/data-validations-xform'
);

const expectations = [
  {
    title: 'list type',
    create: () => new DataValidationsXform(),
    preparedModel: {
      E1: {
        type: 'list',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formulae: ['Ducks'],
      },
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="E1">
          <formula1>Ducks</formula1>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'whole type',
    create: () => new DataValidationsXform(),
    preparedModel: {
      A1: {
        type: 'whole',
        operator: 'between',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formulae: [5, 10],
      },
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="whole" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="A1">
          <formula1>5</formula1>
          <formula2>10</formula2>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'decimal type',
    create: () => new DataValidationsXform(),
    preparedModel: {
      A1: {
        type: 'decimal',
        operator: 'notBetween',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formulae: [5, 10],
      },
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="decimal" operator="notBetween" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="A1">
          <formula1>5</formula1>
          <formula2>10</formula2>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'custom type',
    create: () => new DataValidationsXform(),
    preparedModel: {
      A1: {
        type: 'custom',
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formulae: ['OR(C21=5,C21=7)'],
      },
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="custom" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="A1">
          <formula1>OR(C21=5,C21=7)</formula1>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'renderIn', 'parse'],
  },
  {
    title: 'parse open office',
    create: () => new DataValidationsXform(),
    xml: `
      <dataValidations count="1">
        <dataValidation type="whole" allowBlank="true" showInputMessage="false" sqref="A1">
          <formula1>5</formula1>
          <formula2>10</formula2>
        </dataValidation>
      </dataValidations>
    `,
    parsedModel: {
      A1: {
        type: 'whole',
        operator: 'between',
        allowBlank: true,
        showInputMessage: false,
        formulae: [5, 10],
      },
    },
    tests: ['parse'],
  },
  {
    title: 'optimised',
    create: () => new DataValidationsXform(),
    preparedModel: {
      A1: {type: 'whole', operator: 'between', formulae: [5, 10]},
      A2: {type: 'whole', operator: 'between', formulae: [5, 10]},
      B1: {type: 'whole', operator: 'between', formulae: [5, 10]},
      B2: {type: 'whole', operator: 'between', formulae: [5, 10]},
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="whole" sqref="A1:B2">
          <formula1>5</formula1>
          <formula2>10</formula2>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'parse'],
  },
  {
    title: 'one rectangle across row and column digit boundaries',
    create: () => new DataValidationsXform(),
    preparedModel: {
      Z9: {type: 'whole', operator: 'between', formulae: [0, 'B2']},
      Z10: {type: 'whole', operator: 'between', formulae: [0, 'B2']},
      AA9: {type: 'whole', operator: 'between', formulae: [0, 'B2']},
      AA10: {type: 'whole', operator: 'between', formulae: [0, 'B2']},
    },
    get parsedModel() {
      return this.preparedModel;
    },
    xml: `
      <dataValidations count="1">
        <dataValidation type="whole" sqref="Z9:AA10">
          <formula1>0</formula1>
          <formula2>B2</formula2>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render', 'parse'],
  },
  {
    title: 'does not reuse a cell when expanding an L-shaped validation',
    create: () => new DataValidationsXform(),
    preparedModel: {
      A2: {type: 'whole', operator: 'between', formulae: [0, 4]},
      B1: {type: 'whole', operator: 'between', formulae: [0, 4]},
      B2: {type: 'whole', operator: 'between', formulae: [0, 4]},
    },
    xml: `
      <dataValidations count="2">
        <dataValidation type="whole" sqref="A2:B2">
          <formula1>0</formula1>
          <formula2>4</formula2>
        </dataValidation>
        <dataValidation type="whole" sqref="B1">
          <formula1>0</formula1>
          <formula2>4</formula2>
        </dataValidation>
      </dataValidations>
    `,
    tests: ['render'],
  },
];

describe('DataValidationsXform', () => {
  testXformHelper(expectations);
});
