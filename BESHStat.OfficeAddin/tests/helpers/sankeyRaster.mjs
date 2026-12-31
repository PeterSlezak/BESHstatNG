import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";

// Optional Windows evidence adapter for the Canvas boundary. Only fixture scenes that
// already passed worksheetPlotImages validation reach the independent GDI+ painter.
export function sankeyPainter() {
    const script = process.env.BESH_1009_RASTER_SCRIPT;
    if (!script) return null;
    return (markup, width, height) => {
        const { status, stderr, stdout, error } = spawnSync("powershell.exe",
            ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script, width, height],
            { input: Buffer.from(markup, "utf8").toString("base64"), maxBuffer: width * height * 4 + 65536, timeout: 20000 });
        if (error) throw error;
        assert.equal(status, 0, stderr.toString());
        assert.equal(stdout.length, width * height * 4);
        for (let i = 0; i < stdout.length; i += 4) {
            const blue = stdout[i];
            stdout[i] = stdout[i + 2];
            stdout[i + 2] = blue;
        }
        return stdout;
    };
}
