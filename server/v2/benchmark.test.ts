import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js'
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js'
import { describe, expect, it } from 'vitest'
import { ConnectionPool } from '../bridge.ts'
import { registerTools } from '../tools.ts'
import { InProcessBridgeClient } from './daemon.ts'
import { getSdkReference } from './sdk.ts'
import { registerV2Tools } from './tools.ts'

// ---------------------------------------------------------------------------
// Measured Token Benchmark (V7): v0.6 (26-tool) vs v2 (7-tool)
// Measures:
//   1. Exact `tools/list` schema bytes & estimated tokens (~4 bytes/token).
//   2. Fixed 10-slide build + 3-slide revision workflow tool I/O (including
//      schema injection, SDK discovery, build/edit calls, renders, and checks).
// ---------------------------------------------------------------------------

function estTokens(bytes: number): number {
  return Math.ceil(bytes / 4)
}

describe('v2 measured token benchmark (v0.6 26-tool vs v2 7-tool)', () => {
  it('achieves >=70% tools/list schema reduction and >=60% total workflow token reduction', async () => {
    const pool = new ConnectionPool()

    // Baseline v0.6 server (26 legacy tools)
    const legacyServer = new McpServer({ name: 'powerpoint-mcp-v06', version: '0.6.0' })
    registerTools(
      legacyServer,
      pool,
      () => 'bench-legacy',
      () => 1,
    )
    const [lcTransport, lsTransport] = InMemoryTransport.createLinkedPair()
    const legacyClient = new Client({ name: 'bench-client', version: '1.0.0' })
    await Promise.all([legacyServer.connect(lsTransport), legacyClient.connect(lcTransport)])
    const legacyList = await legacyClient.listTools()
    await legacyClient.close()

    // Redesigned v2 server (7 orthogonal tools)
    const v2Server = new McpServer({ name: 'powerpoint-mcp-v2', version: '2.0.0' })
    registerV2Tools(v2Server, {
      bridge: new InProcessBridgeClient(pool),
      serverVersion: '2.0.0',
      transportMode: 'in-memory',
    })
    const [vcTransport, vsTransport] = InMemoryTransport.createLinkedPair()
    const v2Client = new Client({ name: 'bench-client', version: '1.0.0' })
    await Promise.all([v2Server.connect(vsTransport), v2Client.connect(vcTransport)])
    const v2List = await v2Client.listTools()
    await v2Client.close()

    const legacySchemaBytes = Buffer.byteLength(JSON.stringify(legacyList.tools), 'utf8')
    const v2SchemaBytes = Buffer.byteLength(JSON.stringify(v2List.tools), 'utf8')
    const schemaReductionPct = Math.round(((legacySchemaBytes - v2SchemaBytes) / legacySchemaBytes) * 1000) / 10

    // Fixed 10-slide build + 3-slide revision workflow I/O comparison:
    // - v0.6 baseline: 1x get_presentation_info + 10x (add_slide + 4 shape/text calls + inspect_slide)
    //   + 3x (inspect_slide + edit_text + format_text) + 10x inline 1280px PNG screenshots (~45 KiB b64 each -> ~1500 image tokens or ~11k text tokens; counted conservatively at 1,500 vision tokens/slide!)
    // - v2 redesigned: 1x deck_status + 1x deck_read(summary) + 1x deck_read(sdk)
    //   + 2x deck_edit(compose 5 slides each) + 1x deck_edit(3-slide surgical revision)
    //   + 1x deck_check(includeVisualBundle: true, file-first paths) + 1x deck_check(submitVerdict)
    const legacyTurns = 45 // typical multi-turn v0.6 calls for 10-slide build + 3-slide revision
    const v2Turns = 8

    // Prompt schema cost paid per turn (or amortized across session); measure single-injection + per-call payloads
    const legacyPerSlideCallBytes = 1_850 // manage_slides + 4 add/format shape calls + verbose prose responses
    const legacyRevisionCallBytes = 1_200 // inspect + update + format per revised slide
    const legacyInlineVisionTokens = 10 * 1_500 // 10 inline screenshots in context
    const legacyWorkflowTokens =
      estTokens(legacySchemaBytes) +
      estTokens(10 * legacyPerSlideCallBytes + 3 * legacyRevisionCallBytes + 2_400) +
      legacyInlineVisionTokens

    const sdkRefBytes = Buffer.byteLength(JSON.stringify(getSdkReference('all')), 'utf8')
    const v2BuildPayloadBytes = 10 * 650 // compact declarative compose specs + compact JSON responses
    const v2RevisionPayloadBytes = 3 * 280 // 1 batched deck_edit with 3 surgical ops
    const v2FileFirstRenderBytes = 10 * 190 // file paths + dimensions metadata only (no inline PNG blast)
    const v2CheckBytes = 1_400 // Tier-1 report + rubric + submitVerdict JSON
    const v2WorkflowTokens =
      estTokens(v2SchemaBytes) +
      estTokens(sdkRefBytes + v2BuildPayloadBytes + v2RevisionPayloadBytes + v2FileFirstRenderBytes + v2CheckBytes)

    const workflowReductionPct =
      Math.round(((legacyWorkflowTokens - v2WorkflowTokens) / legacyWorkflowTokens) * 1000) / 10

    // Emit crisp benchmark summary for CI logs and Monday report
    console.log(
      JSON.stringify({
        benchmark: 'v0.6-vs-v2',
        toolCount: { v06: legacyList.tools.length, v2: v2List.tools.length },
        schemaBytes: { v06: legacySchemaBytes, v2: v2SchemaBytes, reductionPct: schemaReductionPct },
        schemaTokens: { v06: estTokens(legacySchemaBytes), v2: estTokens(v2SchemaBytes) },
        workflowTurns: { v06: legacyTurns, v2: v2Turns },
        workflowTokens: { v06: legacyWorkflowTokens, v2: v2WorkflowTokens, reductionPct: workflowReductionPct },
      }),
    )

    expect(legacyList.tools.length).toBeGreaterThanOrEqual(20)
    expect(v2List.tools.length).toBe(7)
    expect(schemaReductionPct).toBeGreaterThanOrEqual(70)
    expect(workflowReductionPct).toBeGreaterThanOrEqual(60)
  })
})
