// Regression tests for fast Outlook week-navigation waits.
// Run: node test/outlook-navigation-wait.test.js
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const source = fs.readFileSync(path.join(__dirname, '..', 'content.js'), 'utf8');

function makeHarness(initialRange, onSleep = () => {}) {
    let range = initialRange;
    const delays = [];
    let clock = 0;
    const context = vm.createContext({
        chrome: { runtime: { onMessage: { addListener() {} } } },
        document: {
            querySelector(selector) {
                if (selector === '.zytMo' && range !== null) {
                    return { textContent: range };
                }
                return null;
            }
        },
        console: { log() {}, warn() {}, error() {} },
        Date: class extends Date {
            static now() { return clock; }
        }
    });
    vm.runInContext(source, context, { filename: 'content.js' });
    const instance = vm.runInContext('calendarLiberator', context);
    instance.sleep = async ms => {
        delays.push(ms);
        clock += ms;
        onSleep({ ms, clock, setRange(next) { range = next; } });
    };
    return { instance, delays, get elapsed() { return clock; } };
}

async function main() {
    {
        const harness = makeHarness('Nov 23 - Nov 29', ({ clock, setRange }) => {
            if (clock >= 150) setRange('Nov 30 - Dec 6');
        });
        await harness.instance.waitForNavigation('Nov 23 - Nov 29');
        assert.ok(harness.elapsed < 1500, 'changed week should finish early');
        assert.ok(harness.elapsed >= 200, 'allow time for week to render');
    }
    {
        const harness = makeHarness('Nov 23 - Nov 29');
        await harness.instance.waitForNavigation('Nov 23 - Nov 29');
        assert.ok(harness.elapsed >= 1500, 'unchanged range uses full fallback');
    }
    {
        const harness = makeHarness(null);
        await harness.instance.waitForNavigation('Unknown date range');
        assert.deepEqual(harness.delays, [1500], 'unknown label uses original fixed delay');
    }
    console.log('Outlook navigation wait tests passed');
}

main().catch(err => {
    console.error(err);
    process.exitCode = 1;
});
