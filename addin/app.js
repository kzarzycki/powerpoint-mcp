/* PowerPoint MCP — WebSocket client */

var ws = null
var reconnectTimer = null
var reconnectAttempt = 0
var BASE_DELAY = 500
var MAX_DELAY = 30000
var officeReady = false
var AsyncFunction = (async () => {}).constructor

/* Office.js initialization */
Office.onReady((info) => {
  officeReady = true
  console.log('Office.js ready:', info.host, info.platform)
  initWebSocket()
})

/* Fallback for browser testing (no Office.js host) */
setTimeout(() => {
  if (!officeReady) {
    console.log('Office.js not detected — standalone mode')
    initWebSocket()
  }
}, 3000)

/* WebSocket connection with exponential backoff */
function initWebSocket() {
  connect()
}

function connect() {
  if (ws) return
  if (reconnectTimer !== null) {
    clearTimeout(reconnectTimer)
    reconnectTimer = null
  }
  updateStatus('connecting')

  var protocol = window.location.protocol === 'https:' ? 'wss:' : 'ws:'
  var host = window.location.host
  var socket
  try {
    socket = new WebSocket(`${protocol}//${host}`)
    ws = socket
  } catch (err) {
    console.error('WebSocket constructor error:', err)
    scheduleReconnect()
    return
  }

  socket.onopen = () => {
    if (ws !== socket) return
    reconnectAttempt = 0
    updateStatus('connected')
    updateBridgeUrl()
    console.log('WebSocket connected')
    var documentUrl = null
    try {
      documentUrl = Office.context.document.url || null
    } catch (_e) {
      // Not available in standalone/browser mode
    }
    socket.send(JSON.stringify({ type: 'ready', documentUrl: documentUrl }))

    // Enable auto-start on document open (shared runtime)
    try {
      if (Office.context.requirements.isSetSupported('SharedRuntime', '1.1')) {
        Office.addin.setStartupBehavior(Office.StartupBehavior.load)
      }
    } catch (_e) {
      // SharedRuntime not available — manual button still works
    }

    // Tag document for auto-show taskpane
    try {
      Office.context.document.settings.set('Office.AutoShowTaskpaneWithDocument', true)
      Office.context.document.settings.saveAsync()
    } catch (_e) {
      // Settings API not available in standalone mode
    }
  }

  socket.onclose = () => {
    if (ws !== socket) return
    ws = null
    updateStatus('disconnected')
    console.log('WebSocket closed')
    scheduleReconnect()
  }

  socket.onerror = (err) => {
    console.error('WebSocket error:', err)
  }

  socket.onmessage = (event) => {
    try {
      const message = JSON.parse(event.data)
      handleCommand(message)
    } catch (err) {
      console.error('Failed to parse message:', err)
    }
  }
}

function scheduleReconnect() {
  if (ws || reconnectTimer !== null) return
  var delay = Math.min(BASE_DELAY * 2 ** reconnectAttempt, MAX_DELAY)
  var jitter = Math.floor(Math.random() * 1000)
  reconnectAttempt++
  console.log(`Reconnecting in ${delay + jitter}ms (attempt ${reconnectAttempt})`)
  reconnectTimer = setTimeout(() => {
    reconnectTimer = null
    connect()
  }, delay + jitter)
}

/* Bridge URL display */
function updateBridgeUrl() {
  var el = document.getElementById('bridge-url')
  if (el) el.textContent = window.location.origin
}

/* Status display */
function updateStatus(state) {
  var el = document.getElementById('status')
  if (!el) return
  var labels = { connected: 'Connected', disconnected: 'Disconnected', connecting: 'Connecting...' }
  el.textContent = labels[state] || state
  el.className = `status ${state}`
}

/* Command queue — Office.js PowerPoint.run() calls must execute sequentially.
   Concurrent calls compete for the same COM context and can deadlock. */
var commandQueue = []
var commandRunning = false

function processQueue() {
  if (commandRunning || commandQueue.length === 0) return
  commandRunning = true
  var next = commandQueue.shift()
  next().finally(() => {
    commandRunning = false
    processQueue()
  })
}

/* Command handler — dispatches actions to execution functions */
function handleCommand(message) {
  if (message.type !== 'command' || !message.id) return

  if (message.action === 'executeCode') {
    commandQueue.push(() => executeCode(message.params.code, message.id))
    processQueue()
  } else if (message.action === 'executeBatch') {
    commandQueue.push(() => executeBatch(message.params.ops || [], message.id))
    processQueue()
  } else if (message.action === 'getCapabilities') {
    handleGetCapabilities(message.id)
  } else {
    sendError(message.id, { message: `Unknown action: ${message.action}` })
  }
}

/* Probe Office.js PowerPointApi requirement sets (1.1..1.10) */
function handleGetCapabilities(requestId) {
  const sets = ['1.1', '1.2', '1.3', '1.4', '1.5', '1.6', '1.7', '1.8', '1.9', '1.10']
  const caps = {}
  for (let i = 0; i < sets.length; i++) {
    const ver = sets[i]
    try {
      caps[`PowerPointApi_${ver}`] = Boolean(Office?.context?.requirements?.isSetSupported('PowerPointApi', ver))
    } catch (_e) {
      caps[`PowerPointApi_${ver}`] = false
    }
  }
  try {
    caps.SharedRuntime = Boolean(Office?.context?.requirements?.isSetSupported('SharedRuntime', '1.1'))
  } catch (_e) {
    caps.SharedRuntime = false
  }
  sendResponse(requestId, caps)
}

/* Trusted `pp` batch interpreter — executes a validated array of typed operations in one PowerPoint.run() */
function executeBatch(ops, requestId) {
  if (typeof PowerPoint === 'undefined') {
    sendError(requestId, {
      message: 'PowerPoint not available — running in standalone mode',
      code: 'NotInOffice',
    })
    return Promise.resolve()
  }

  return PowerPoint.run(async (context) => {
    const completed = []
    let failed = null
    const unattempted = []
    const slides = context.presentation.slides

    // P1-06: Capture initial slide-number -> stable slideId mapping at batch start
    // and pre-validate all numeric references BEFORE mutating anything.
    slides.load('items')
    await context.sync()
    const initialSlideIds = slides.items.map((s) => s.id)
    const deletedSlideIds = new Set()
    const createdSlideIds = new Map()
    let lastCreatedSlideId = null

    for (let v = 0; v < ops.length; v++) {
      const checkOp = ops[v]
      if (checkOp.op !== 'addSlide' && checkOp.slide !== undefined && !checkOp.slideId) {
        const idx = checkOp.slide - 1
        if (idx < 0 || idx >= initialSlideIds.length) {
          throw new Error(
            `Pre-validation failed at op[${v}] (${checkOp.op}): slide ${checkOp.slide} out of range (1..${initialSlideIds.length})`,
          )
        }
      }
      if (checkOp.op === 'duplicateSlide' && checkOp.insertAfter !== undefined && !checkOp.insertAfterSlideId) {
        const afterIdx = checkOp.insertAfter - 1
        if (afterIdx < 0 || afterIdx >= initialSlideIds.length) {
          throw new Error(
            `Pre-validation failed at op[${v}] (duplicateSlide): insertAfter ${checkOp.insertAfter} out of range (1..${initialSlideIds.length})`,
          )
        }
      }
    }

    async function resolveSlide(slideOneBased, slideId) {
      let targetId = slideId
      if (targetId === '$lastCreated') {
        if (!lastCreatedSlideId) {
          throw new Error(
            'Slide reference "$lastCreated" used before any addSlide/duplicateSlide succeeded in this batch',
          )
        }
        targetId = lastCreatedSlideId
      } else if (typeof targetId === 'string' && targetId.startsWith('$created:')) {
        const resolvedCreated = createdSlideIds.get(targetId)
        if (!resolvedCreated) {
          throw new Error(`Slide reference "${targetId}" was not created earlier in this batch`)
        }
        targetId = resolvedCreated
      } else if (!targetId) {
        const idx = (slideOneBased || 1) - 1
        targetId = initialSlideIds[idx]
        if (!targetId) {
          throw new Error(`Slide ${slideOneBased} out of range (1..${initialSlideIds.length})`)
        }
      }

      if (deletedSlideIds.has(targetId)) {
        throw new Error(`Slide "${targetId}" was already deleted by an earlier operation in this batch`)
      }

      slides.load('items')
      await context.sync()
      for (let i = 0; i < slides.items.length; i++) {
        if (slides.items[i].id === targetId) return { slide: slides.items[i], index: i }
      }
      throw new Error(`Slide id "${targetId}" not found`)
    }

    async function findShape(slide, shapeId) {
      slide.shapes.load('items/id,items/name')
      await context.sync()
      for (let i = 0; i < slide.shapes.items.length; i++) {
        if (slide.shapes.items[i].id === shapeId) return slide.shapes.items[i]
      }
      throw new Error(`Shape "${shapeId}" not found`)
    }

    function applyFont(fontObj, spec) {
      if (!spec || !fontObj) return
      if (spec.size !== undefined) fontObj.size = spec.size
      if (spec.bold !== undefined) fontObj.bold = spec.bold
      if (spec.italic !== undefined) fontObj.italic = spec.italic
      if (spec.color) fontObj.color = spec.color
      if (spec.name) fontObj.name = spec.name
    }

    for (let opIndex = 0; opIndex < ops.length; opIndex++) {
      const op = ops[opIndex]
      try {
        const opResult = { index: opIndex, op: op.op }

        if (op.op === 'addSlide') {
          const addOpts = {}
          if (op.layoutId) addOpts.layoutId = op.layoutId
          if (op.slideMasterId) addOpts.slideMasterId = op.slideMasterId
          slides.add(addOpts)
          await context.sync()
          slides.load('items')
          await context.sync()
          const created = slides.items[slides.items.length - 1]
          lastCreatedSlideId = created.id
          if (op.refId) createdSlideIds.set(op.refId, created.id)
          if (typeof op.position === 'number') {
            created.moveTo(Math.max(0, op.position - 1))
            await context.sync()
          }
          opResult.slideId = created.id
          if (op.refId) opResult.refId = op.refId
          opResult.slideCount = slides.items.length
        } else if (op.op === 'duplicateSlide') {
          const dupSource = await resolveSlide(op.slide, op.slideId)
          if (
            typeof dupSource.slide.exportAsBase64 !== 'function' ||
            typeof context.presentation.insertSlidesFromBase64 !== 'function'
          ) {
            throw new Error(
              'PowerPointApi 1.8 slide.exportAsBase64 / insertSlidesFromBase64 is not supported on this host',
            )
          }
          const exported = dupSource.slide.exportAsBase64()
          await context.sync()
          const beforeIds = new Set(slides.items.map((s) => s.id))
          let targetAfterId = dupSource.slide.id
          if (op.insertAfter !== undefined || op.insertAfterSlideId) {
            const afterTarget = await resolveSlide(op.insertAfter, op.insertAfterSlideId)
            targetAfterId = afterTarget.slide.id
          }
          context.presentation.insertSlidesFromBase64(exported.value, {
            formatting: 'KeepSourceFormatting',
            targetSlideId: targetAfterId,
          })
          await context.sync()
          slides.load('items')
          await context.sync()
          const inserted = slides.items.find((s) => !beforeIds.has(s.id)) || slides.items[slides.items.length - 1]
          if (inserted) {
            lastCreatedSlideId = inserted.id
            if (op.refId) createdSlideIds.set(op.refId, inserted.id)
            opResult.slideId = inserted.id
          }
          if (op.refId) opResult.refId = op.refId
          opResult.duplicatedFromSlideId = dupSource.slide.id
          opResult.slideCount = slides.items.length
        } else if (op.op === 'insertImage') {
          const imgTarget = await resolveSlide(op.slide, op.slideId)
          if (
            typeof Office === 'undefined' ||
            !Office?.context?.document ||
            typeof Office.context.document.setSelectedDataAsync !== 'function'
          ) {
            throw new Error(
              'UNSUPPORTED_HOST: Office Common API setSelectedDataAsync(CoercionType.Image) is not supported on this host',
            )
          }
          if (typeof Office.context.document.goToByIdAsync !== 'function') {
            throw new Error(
              'UNSUPPORTED_HOST: Office.context.document.goToByIdAsync is required to guarantee image insertion targets the requested slide',
            )
          }
          // P1-F: Snapshot target slide shapes BEFORE insertion so we can verify the image actually landed there
          imgTarget.slide.shapes.load('items')
          await context.sync()
          const beforeShapeIds = new Set(imgTarget.slide.shapes.items.map((sh) => sh.id))

          const imgOpts = { coercionType: Office.CoercionType.Image }
          if (op.left !== undefined) imgOpts.imageLeft = op.left
          if (op.top !== undefined) imgOpts.imageTop = op.top
          if (op.width !== undefined) imgOpts.imageWidth = op.width
          if (op.height !== undefined) imgOpts.imageHeight = op.height
          await new Promise((resolveImg, rejectImg) => {
            Office.context.document.goToByIdAsync(imgTarget.index + 1, Office.GoToType.Index, (navRes) => {
              if (navRes.status !== Office.AsyncResultStatus.Succeeded) {
                rejectImg(
                  new Error(
                    `TARGET_SLIDE_NAVIGATION_FAILED: Could not activate target slide ${imgTarget.index + 1} (${imgTarget.slide.id}): ${navRes.error?.message || 'unknown error'}`,
                  ),
                )
                return
              }
              Office.context.document.setSelectedDataAsync(op.base64Data, imgOpts, (res) => {
                if (res.status === Office.AsyncResultStatus.Succeeded) resolveImg()
                else rejectImg(new Error(res.error?.message || 'setSelectedDataAsync failed'))
              })
            })
          })
          // Verify the newly inserted image shape actually appeared on the requested target slide
          imgTarget.slide.shapes.load('items')
          await context.sync()
          const insertedShapes = imgTarget.slide.shapes.items.filter((sh) => !beforeShapeIds.has(sh.id))
          if (insertedShapes.length === 0) {
            throw new Error(
              `IMAGE_INSERT_TARGET_MISMATCH: setSelectedDataAsync succeeded, but no new shape appeared on target slide ${imgTarget.index + 1} (${imgTarget.slide.id}).`,
            )
          }
          opResult.slideId = imgTarget.slide.id
          opResult.shapeId = insertedShapes[insertedShapes.length - 1].id
          opResult.verifiedOnTargetSlide = true
          opResult.inserted = true
        } else if (op.op === 'deleteSlide') {
          const delTarget = await resolveSlide(op.slide, op.slideId)
          delTarget.slide.delete()
          await context.sync()
          deletedSlideIds.add(delTarget.slide.id)
          opResult.deletedSlideId = delTarget.slide.id
        } else if (op.op === 'reorderSlide') {
          const moveTarget = await resolveSlide(op.slide, op.slideId)
          moveTarget.slide.moveTo(Math.max(0, op.toPosition - 1))
          await context.sync()
          opResult.slideId = moveTarget.slide.id
        } else if (op.op === 'addTextBox' || op.op === 'addShape') {
          const target = await resolveSlide(op.slide, op.slideId)
          let shape
          if (op.op === 'addTextBox') {
            shape = target.slide.shapes.addTextBox(op.text || '', {
              left: op.left,
              top: op.top,
              width: op.width,
              height: op.height,
            })
          } else {
            shape = target.slide.shapes.addGeometricShape(op.geometry || 'Rectangle', {
              left: op.left,
              top: op.top,
              width: op.width,
              height: op.height,
            })
            if (op.text !== undefined) {
              shape.textFrame.textRange.text = op.text
            }
          }
          if (op.name) shape.name = op.name
          if (op.fill) shape.fill.setSolidColor(op.fill)
          if (shape.lineFormat) {
            if (op.lineVisible !== undefined) shape.lineFormat.visible = op.lineVisible
            if (op.lineColor) shape.lineFormat.color = op.lineColor
            if (op.lineWeight !== undefined) shape.lineFormat.weight = op.lineWeight
          }
          if (op.font) {
            applyFont(shape.textFrame.textRange.font, op.font)
          }
          shape.load('id,name')
          await context.sync()
          opResult.shapeId = shape.id
          opResult.name = shape.name
        } else if (op.op === 'addTable') {
          const tblSlide = await resolveSlide(op.slide, op.slideId)
          const tableAddOptions = {
            left: op.left,
            top: op.top,
            width: op.width,
            height: op.height,
            values: op.values,
          }
          // P1-E2: Pass official PowerPointApi 1.8 uniformCellProperties.font at creation time
          if (op.font) {
            const cellFontProps = {}
            if (op.font.size !== undefined) cellFontProps.size = op.font.size
            if (op.font.color) cellFontProps.color = op.font.color
            if (op.font.name) cellFontProps.name = op.font.name
            if (op.font.bold !== undefined) cellFontProps.bold = op.font.bold
            if (op.font.italic !== undefined) cellFontProps.italic = op.font.italic
            tableAddOptions.uniformCellProperties = { font: cellFontProps }
          }
          const tblShape = tblSlide.slide.shapes.addTable(op.rows, op.cols, tableAddOptions)
          tblShape.load('id,name')
          await context.sync()
          let fontApplied = false
          // P1-E2: Apply & verify cell typography via PowerPointApi 1.8 table.getCell() / cell.body;
          // fail closed if requested typography cannot be applied on this host.
          if (op.font) {
            const tbl = tblShape.table || (typeof tblShape.getTable === 'function' ? tblShape.getTable() : null)
            const getCellFn =
              tbl && typeof tbl.getCell === 'function'
                ? (r, c) => tbl.getCell(r, c)
                : tbl && typeof tbl.getCellOrNullObject === 'function'
                  ? (r, c) => tbl.getCellOrNullObject(r, c)
                  : null
            if (!getCellFn) {
              throw new Error(
                'UNSUPPORTED_TABLE_TYPOGRAPHY: Live PowerPoint host does not expose table.getCell() to apply requested table font typography',
              )
            }
            const cells = []
            for (let r = 0; r < op.rows; r++) {
              for (let c = 0; c < op.cols; c++) {
                const cell = getCellFn(r, c)
                if (typeof cell?.load === 'function') cell.load('isNullObject')
                cells.push({ r, c, cell })
              }
            }
            await context.sync()
            let appliedCells = 0
            for (const entry of cells) {
              const cell = entry.cell
              if (!cell || cell.isNullObject) {
                throw new Error(
                  `UNSUPPORTED_TABLE_TYPOGRAPHY: Table cell (${entry.r},${entry.c}) was null/unavailable on this PowerPoint host`,
                )
              }
              const targetFont =
                cell.font || cell.body?.font || cell.body?.textRange?.font || cell.textFrame?.textRange?.font
              if (!targetFont) {
                throw new Error(
                  `UNSUPPORTED_TABLE_TYPOGRAPHY: Table cell (${entry.r},${entry.c}) does not expose a writable font object on this PowerPoint host`,
                )
              }
              applyFont(targetFont, op.font)
              appliedCells++
            }
            if (appliedCells !== op.rows * op.cols) {
              throw new Error(
                `UNSUPPORTED_TABLE_TYPOGRAPHY: Applied table font to only ${appliedCells}/${op.rows * op.cols} cells`,
              )
            }
            await context.sync()
            fontApplied = true
          }
          opResult.shapeId = tblShape.id
          if (fontApplied) opResult.fontApplied = op.font
        } else if (op.op === 'setText') {
          const stSlide = await resolveSlide(op.slide, op.slideId)
          const stShape = await findShape(stSlide.slide, op.shapeId)
          stShape.textFrame.textRange.text = op.text
          if (op.font) {
            applyFont(stShape.textFrame.textRange.font, op.font)
          }
          await context.sync()
          opResult.shapeId = op.shapeId
        } else if (op.op === 'setStyle') {
          const sySlide = await resolveSlide(op.slide, op.slideId)
          const syShape = await findShape(sySlide.slide, op.shapeId)
          if (op.fill) syShape.fill.setSolidColor(op.fill)
          if (syShape.lineFormat) {
            if (op.lineVisible !== undefined) syShape.lineFormat.visible = op.lineVisible
            if (op.lineColor) syShape.lineFormat.color = op.lineColor
            if (op.lineWeight !== undefined) syShape.lineFormat.weight = op.lineWeight
          }
          if (op.font) {
            const tf = syShape.getTextFrameOrNullObject()
            await context.sync()
            if (!tf.isNullObject) {
              applyFont(tf.textRange.font, op.font)
            }
          }
          await context.sync()
          opResult.shapeId = op.shapeId
        } else if (op.op === 'setGeometry') {
          const gSlide = await resolveSlide(op.slide, op.slideId)
          const gShape = await findShape(gSlide.slide, op.shapeId)
          if (op.left !== undefined) gShape.left = op.left
          if (op.top !== undefined) gShape.top = op.top
          if (op.width !== undefined) gShape.width = op.width
          if (op.height !== undefined) gShape.height = op.height
          await context.sync()
          opResult.shapeId = op.shapeId
        } else if (op.op === 'deleteShapes') {
          // P1-07: Load shapes once and validate ALL shapeIds BEFORE queuing any deletions
          const dsSlide = await resolveSlide(op.slide, op.slideId)
          const ids = op.shapeIds || []
          dsSlide.slide.shapes.load('items/id,items/name')
          await context.sync()
          const byId = new Map()
          for (let s = 0; s < dsSlide.slide.shapes.items.length; s++) {
            byId.set(dsSlide.slide.shapes.items[s].id, dsSlide.slide.shapes.items[s])
          }
          const missing = ids.filter((id) => !byId.has(id))
          if (missing.length > 0) {
            throw new Error(`Shape(s) not found before delete: ${missing.join(', ')}`)
          }
          for (let d = 0; d < ids.length; d++) {
            byId.get(ids[d]).delete()
          }
          await context.sync()
          opResult.deletedShapeIds = ids
        } else if (op.op === 'setBackground') {
          const bgSlide = await resolveSlide(op.slide, op.slideId)
          if (bgSlide.slide.background?.fill) {
            bgSlide.slide.background.fill.setSolidColor(op.color)
            await context.sync()
            opResult.color = op.color
          } else {
            throw new Error('PowerPointApi 1.10 slide.background.fill is not supported on this host')
          }
        } else {
          throw new Error(`Unsupported batch operation: ${op.op}`)
        }

        completed.push(opResult)
      } catch (opErr) {
        failed = {
          index: opIndex,
          op: op.op,
          message: opErr?.message ? opErr.message : String(opErr),
        }
        for (let rem = opIndex + 1; rem < ops.length; rem++) {
          unattempted.push(rem)
        }
        break
      }
    }

    return { completed: completed, failed: failed, unattempted: unattempted }
  })
    .then((result) => {
      sendResponse(requestId, result)
    })
    .catch((error) => {
      sendError(requestId, {
        message: error.message || String(error),
        code: error.code || 'BatchExecutionError',
      })
    })
}

/* Execute a code string inside PowerPoint.run() via AsyncFunction */
function executeCode(code, requestId) {
  if (typeof PowerPoint === 'undefined') {
    sendError(requestId, {
      message: 'PowerPoint not available — running in standalone mode',
      code: 'NotInOffice',
    })
    return Promise.resolve()
  }

  return PowerPoint.run((context) => {
    var fn = new AsyncFunction('context', 'PowerPoint', code)
    return fn(context, PowerPoint)
  })
    .then((result) => {
      sendResponse(requestId, result === undefined ? null : result)
    })
    .catch((error) => {
      var errorObj = {
        message: error.message || String(error),
        code: error.code || 'UnknownError',
      }
      if (error.debugInfo) {
        errorObj.debugInfo = error.debugInfo
      }
      sendError(requestId, errorObj)
    })
}

/* Send a success response to the server */
function sendResponse(id, data) {
  if (ws && ws.readyState === WebSocket.OPEN) {
    ws.send(JSON.stringify({ type: 'response', id: id, data: data }))
  }
}

/* Send an error response to the server */
function sendError(id, error) {
  if (ws && ws.readyState === WebSocket.OPEN) {
    ws.send(JSON.stringify({ type: 'error', id: id, error: error }))
  }
}
