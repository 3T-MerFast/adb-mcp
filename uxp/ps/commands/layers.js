/* MIT License
 *
 * Copyright (c) 2025 Mike Chambers
 *
 * Permission is hereby granted, free of charge, to any person obtaining a copy
 * of this software and associated documentation files (the "Software"), to deal
 * in the Software without restriction, including without limitation the rights
 * to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
 * copies of the Software, and to permit persons to whom the Software is
 * furnished to do so, subject to the following conditions:
 *
 * The above copyright notice and this permission notice shall be included in all
 * copies or substantial portions of the Software.
 *
 * THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
 * IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
 * FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
 * AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
 * LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
 * OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
 * SOFTWARE.
 */

const { app, constants, action, imaging } = require("photoshop");
const fs = require("uxp").storage.localFileSystem;

// Cache the last-set typographic pt size per layer id.
// This is needed because after any batchPlay SET, PS's internal format switches
// so that batchPlay GET returns (actual_pt × ~4.83) instead of actual_pt.
// The cache lets subsequent editTextLayer calls know the real pt to preserve.
const _layerPtCache = new Map();

const {
    setVisibleAllLayers,
    findLayer,
    execute,
    parseColor,
    getAnchorPosition,
    getInterpolationMethod,
    getBlendMode,
    getJustificationMode,
    selectLayer,
    hasActiveSelection,
    _saveDocumentAs,
    convertFontSize,
    convertFromPhotoshopFontSize
} = require("./utils");


// Function to capture visibility state
const _captureVisibilityState = (layers) => {
    const state = new Map();

    const capture = (layerSet) => {
        for (const layer of layerSet) {
            state.set(layer.id, layer.visible);
            if (layer.layers && layer.layers.length > 0) {
                capture(layer.layers);
            }
        }
    };

    capture(layers);
    return state;
};

// Function to restore visibility state
const _restoreVisibilityState = async (state) => {
    const restore = (layerSet) => {
        for (const layer of layerSet) {
            if (state.has(layer.id)) {
                layer.visible = state.get(layer.id);
            }

            if (layer.layers && layer.layers.length > 0) {
                restore(layer.layers);
            }
        }
    };

    await execute(async () => {
        restore(app.activeDocument.layers);
    });
};

const exportLayersAsPng = async (command) => {
    let options = command.options;
    let layersInfo = options.layersInfo;

    const results = [];


    let originalState;
    await execute(async () => {
        originalState = _captureVisibilityState(app.activeDocument.layers);
        setVisibleAllLayers(false);
    });

    for (const info of layersInfo) {
        let result = {};

        let layer = findLayer(info.layerId);

        try {
            if (!layer) {
                throw new Error(
                    `exportLayersAsPng: Could not find layer with ID: [${info.layerId}]` // Fixed error message
                );
            }
            await execute(async () => {
                layer.visible = true;
            });

            let tmp = await _saveDocumentAs(info.filePath, "PNG");

            result = {
                ...tmp,
                layerId: info.layerId,
                success: true
            };

        } catch (e) {
            result = {
                ...info,
                success: false,
                message: e.message
            };
        } finally {
            if (layer) {
                await execute(async () => {
                    layer.visible = false;
                });
            }
        }

        results.push(result);
    }

    await execute(async () => {
        await _restoreVisibilityState(originalState);
    })

    return results;
};

const scaleLayer = async (command) => {
    let options = command.options;

    let layerId = options.layerId;
    let layer = findLayer(layerId);

    if (!layer) {
        throw new Error(
            `scaleLayer : Could not find layer with ID : [${layerId}]`
        );
    }

    await execute(async () => {
        selectLayer(layer, true);

        let anchor = getAnchorPosition(options.anchorPosition);
        let interpolation = getInterpolationMethod(options.interpolationMethod);

        await layer.scale(options.width, options.height, anchor, {
            interpolation: interpolation,
        });
    });
};

const setLayerLocked = async (command) => {
    let options = command.options;

    let layerId = options.layerId;
    let layer = findLayer(layerId);

    if (!layer) {
        throw new Error(
            `setLayerLocked : Could not find layer with ID : [${layerId}]`
        );
    }

    await execute(async () => {
        selectLayer(layer, true);

        // applyLocking with protectAll toggles the full "lock all" state.
        // protectAll:true makes the layer untransformable/unmovable/uneditable;
        // false clears every lock. Used as a hard guardrail so protected
        // layers (e.g. the dog body) cannot be scaled/moved by mistake.
        await action.batchPlay(
            [
                {
                    _obj: "applyLocking",
                    _target: [
                        {
                            _ref: "layer",
                            _enum: "ordinal",
                            _value: "targetEnum",
                        },
                    ],
                    layerLocking: {
                        _obj: "layerLocking",
                        protectAll: options.locked,
                    },
                },
            ],
            {}
        );
    });
};

const rotateLayer = async (command) => {
    let options = command.options;

    let layerId = options.layerId;
    let layer = findLayer(layerId);

    if (!layer) {
        throw new Error(
            `rotateLayer : Could not find layer with ID : [${layerId}]`
        );
    }

    await execute(async () => {
        selectLayer(layer, true);

        let anchor = getAnchorPosition(options.anchorPosition);
        let interpolation = getInterpolationMethod(options.interpolationMethod);

        await layer.rotate(options.angle, anchor, {
            interpolation: interpolation,
        });
    });
};

const flipLayer = async (command) => {
    let options = command.options;

    let layerId = options.layerId;
    let layer = findLayer(layerId);

    if (!layer) {
        throw new Error(
            `flipLayer : Could not find layer with ID : [${layerId}]`
        );
    }

    await execute(async () => {
        selectLayer(layer, true);

        await layer.flip(options.axis);
    });
};

const deleteLayer = async (command) => {
    let options = command.options;

    let layerId = options.layerId;
    let layer = findLayer(layerId);

    if (!layer) {
        throw new Error(
            `setLayerVisibility : Could not find layer with ID : [${layerId}]`
        );
    }

    await execute(async () => {
        layer.delete();
    });
};

const renameLayer = async (command) => {
    let options = command.options;

    let layerId = options.layerId;
    let newLayerName = options.newLayerName;

    await _renameLayer(layerId, newLayerName)
};

const _renameLayer = async (layerId, layerName) => {

    let layer = findLayer(layerId);

    if (!layer) {
        throw new Error(
            `_renameLayer : Could not find layer with ID : [${layerId}]`
        );
    }

    await execute(async () => {
        layer.name = layerName;
    });
}

const renameLayers = async (command) => {
    let options = command.options;

    let data = options.layerData;

    for(const d of data) {
        await _renameLayer(d.layer_id, d.new_layer_name)
    }
};

const groupLayers = async (command) => {
    let options = command.options;
    const layerIds = options.layerIds;

    let layers = [];

    for (const layerId of layerIds) {

        let layer = findLayer(layerId);

        if (!layer) {
            throw new Error(
                `groupLayers : Could not find layerId : ${layerId}`
            );
        }

        layers.push(layer);
    }

    await execute(async () => {
        await app.activeDocument.createLayerGroup({
            name: options.groupName,
            fromLayers: layers,
        });
    });
};

const setLayerVisibility = async (command) => {
    let options = command.options;

    let layerId = options.layerId;
    let layer = findLayer(layerId);

    if (!layer) {
        throw new Error(
            `setLayerVisibility : Could not find layer with ID : [${layerId}]`
        );
    }

    await execute(async () => {
        layer.visible = options.visible;
    });
};

const translateLayer = async (command) => {
    let options = command.options;

    let layerId = options.layerId;
    let layer = findLayer(layerId);

    if (!layer) {
        throw new Error(
            `translateLayer : Could not find layer with ID : [${layerId}]`
        );
    }

    await execute(async () => {
        selectLayer(layer, true);

        await layer.translate(options.xOffset, options.yOffset);
    });
};

const setLayerProperties = async (command) => {
    let options = command.options;

    let layerId = options.layerId;
    let layer = findLayer(layerId);

    if (!layer) {
        throw new Error(
            `setLayerProperties : Could not find layer with ID : [${layerId}]`
        );
    }

    await execute(async () => {
        layer.blendMode = getBlendMode(options.blendMode);
        layer.opacity = options.layerOpacity;
        layer.fillOpacity = options.fillOpacity;

        if (layer.isClippingMask != options.isClippingMask) {
            selectLayer(layer, true);
            let command = options.isClippingMask
                ? {
                    _obj: "groupEvent",
                    _target: [
                        {
                            _enum: "ordinal",
                            _ref: "layer",
                            _value: "targetEnum",
                        },
                    ],
                }
                : {
                    _obj: "ungroup",
                    _target: [
                        {
                            _enum: "ordinal",
                            _ref: "layer",
                            _value: "targetEnum",
                        },
                    ],
                };

            await action.batchPlay([command], {});
        }
    });
};

const duplicateLayer = async (command) => {
    let options = command.options;

    await execute(async () => {
        let layer = findLayer(options.sourceLayerId);

        if (!layer) {
            throw new Error(
                `duplicateLayer : Could not find sourceLayerId : ${options.sourceLayerId}`
            );
        }

        let d = await layer.duplicate();
        d.name = options.duplicateLayerName;
    });
};

const flattenAllLayers = async (command) => {
    const options = command.options;
    const layerName = options.layerName

    await execute(async () => {
        await app.activeDocument.flatten();

        let layers = app.activeDocument.layers;

        if (layers.length != 1) {
            throw new Error(`flattenAllLayers : Unknown error`);
        }

        let l = layers[0];
        l.allLocked = false;
        l.name = layerName;
    });
};

const getLayerBounds = async (command) => {
    let options = command.options;
    let layerId = options.layerId;

    let layer = findLayer(layerId);

    if (!layer) {
        throw new Error(
            `getLayerBounds : Could not find layerId : ${layerId}`
        );
    }

    let b = layer.bounds;
    return { left: b.left, top: b.top, bottom: b.bottom, right: b.right };
};

const rasterizeLayer = async (command) => {
    let options = command.options;
    let layerId = options.layerId;

    let layer = findLayer(layerId);

    if (!layer) {
        throw new Error(
            `rasterizeLayer : Could not find layerId : ${layerId}`
        );
    }

    await execute(async () => {
        layer.rasterize(constants.RasterizeType.ENTIRELAYER);
    });
};

const editTextLayer = async (command) => {
    let options = command.options;

    let layerId = options.layerId;
    let layer = findLayer(layerId);

    if (!layer) {
        throw new Error(`editTextLayer : Could not find layerId : ${layerId}`);
    }

    if (layer.kind.toUpperCase() != constants.LayerKind.TEXT.toUpperCase()) {
        throw new Error(`editTextLayer : Layer type must be TEXT : ${layer.kind}`);
    }

    await execute(async () => {
        selectLayer(layer, true);

        // Read current content via batchPlay
        const getResult = await action.batchPlay([{
            _obj: "get",
            _target: [{_ref: "layer", _id: layerId}]
        }], {});

        const textLayerDesc = getResult[0] && getResult[0].textKey;
        if (!textLayerDesc) {
            throw new Error(`editTextLayer : Could not get text descriptor for layerId : ${layerId}`);
        }

        const currentContent = textLayerDesc.textKey || "";
        const newContent = (options.contents != null) ? options.contents : currentContent;

        const currentStyleRanges = textLayerDesc.textStyleRange || [];
        const firstStyle = currentStyleRanges.length > 0 ? currentStyleRanges[0].textStyle : null;
        const newLen = newContent.length;

        // Determine the actual typographic pt to use:
        // 1. Explicit caller option (most authoritative)
        // 2. Cache from a previous batchPlay SET (batchPlay GET becomes ×4.83 after first SET)
        // 3. batchPlay GET value — only trustworthy for original unedited layers (GET = actual_pt)
        let actualPt;
        if (options.fontSize != null) {
            actualPt = options.fontSize;
        } else if (_layerPtCache.has(layerId)) {
            actualPt = _layerPtCache.get(layerId);
        } else {
            const sizeDesc = firstStyle && firstStyle.size;
            actualPt = (sizeDesc && sizeDesc._value != null) ? sizeDesc._value : 12;
        }

        // Font name: option → current style
        let fontPostScriptName;
        if (options.fontName != null) {
            fontPostScriptName = options.fontName;
        } else if (firstStyle && firstStyle.fontPostScriptName) {
            fontPostScriptName = firstStyle.fontPostScriptName;
        }

        // Color: option → current style
        let color;
        if (options.textColor != null) {
            const existingColor = (firstStyle && firstStyle.color) || {};
            const greenKey = "grain" in existingColor ? "grain" : "green";
            color = {
                _obj: "RGBColor",
                red: options.textColor.red,
                [greenKey]: options.textColor.green,
                blue: options.textColor.blue
            };
        } else if (firstStyle && firstStyle.color) {
            color = firstStyle.color;
        }

        const minStyle = {_obj: "textStyle", size: {_unit: "pointsUnit", _value: actualPt}};
        if (fontPostScriptName) minStyle.fontPostScriptName = fontPostScriptName;
        if (color) minStyle.color = color;

        // ALWAYS include textStyleRange — omitting it causes PS to read back the ×4.83
        // GET value and write it as the new pt, corrupting size on every content-only edit.
        const setDescriptor = {
            _obj: "textLayer",
            textKey: newContent,
            textStyleRange: [{
                _obj: "textStyleRange",
                from: 0,
                to: newLen,
                textStyle: minStyle
            }]
        };

        await action.batchPlay([{
            _obj: "set",
            _target: [{_ref: "textLayer", _enum: "ordinal", _value: "targetEnum"}],
            to: setDescriptor
        }], {});

        _layerPtCache.set(layerId, actualPt);
    });
}

const moveLayer = async (command) => {
    let options = command.options;

    let layerId = options.layerId;
    let layer = findLayer(layerId);

    if (!layer) {
        throw new Error(`moveLayer : Could not find layerId : ${layerId}`);
    }

    let position;
    switch (options.position) {
        case "TOP":
            position = "front";
            break;
        case "BOTTOM":
            position = "back";
            break;
        case "UP":
            position = "next";
            break;
        case "DOWN":
            position = "previous";
            break;
        default:
            throw new Error(
                `moveLayer: Unknown placement : ${options.position}`
            );
    }

    await execute(async () => {
        selectLayer(layer, true);

        let commands = [
            {
                _obj: "move",
                _target: [
                    {
                        _enum: "ordinal",
                        _ref: "layer",
                        _value: "targetEnum",
                    },
                ],
                to: {
                    _enum: "ordinal",
                    _ref: "layer",
                    _value: position,
                },
            },
        ];

        await action.batchPlay(commands, {});
    });
};

const createMultiLineTextLayer = async (command) => {
    let options = command.options;

    await execute(async () => {
        let c = parseColor(options.textColor);

        let fontSize = convertFontSize(options.fontSize);

        let contents = options.contents.replace(/\\n/g, "\n");

        let a = await app.activeDocument.createTextLayer({
            //blendMode: constants.BlendMode.DISSOLVE,//ignored
            textColor: c,
            //color:constants.LabelColors.BLUE,//ignored
            //opacity:50, //ignored
            //name: "layer name",//ignored
            contents: contents,
            fontSize: fontSize,
            fontName: options.fontName, //"ArialMT",
            position: options.position, //y is the baseline of the text. Not top left
        });

        //https://developer.adobe.com/photoshop/uxp/2022/ps_reference/classes/layer/

        a.blendMode = getBlendMode(options.blendMode);
        a.name = options.layerName;
        a.opacity = options.opacity;

        await a.textItem.convertToParagraphText();
        a.textItem.paragraphStyle.justification = getJustificationMode(
            options.justification
        );

        selectLayer(a, true);
        let commands = [
            // Set current text layer
            {
                _obj: "set",
                _target: [
                    {
                        _enum: "ordinal",
                        _ref: "textLayer",
                        _value: "targetEnum",
                    },
                ],
                to: {
                    _obj: "textLayer",

                    textShape: [
                        {
                            _obj: "textShape",
                            bounds: {
                                _obj: "rectangle",
                                bottom: options.bounds.bottom,
                                left: options.bounds.left,
                                right: options.bounds.right,
                                top: options.bounds.top,
                            },
                            char: {
                                _enum: "char",
                                _value: "box",
                            },
                            columnCount: 1,
                            columnGutter: {
                                _unit: "pointsUnit",
                                _value: 0.0,
                            },
                            firstBaselineMinimum: {
                                _unit: "pointsUnit",
                                _value: 0.0,
                            },
                            frameBaselineAlignment: {
                                _enum: "frameBaselineAlignment",
                                _value: "alignByAscent",
                            },
                            orientation: {
                                _enum: "orientation",
                                _value: "horizontal",
                            },
                            rowCount: 1,
                            rowGutter: {
                                _unit: "pointsUnit",
                                _value: 0.0,
                            },
                            rowMajorOrder: true,
                            spacing: {
                                _unit: "pointsUnit",
                                _value: 0.0,
                            },
                            transform: {
                                _obj: "transform",
                                tx: 0.0,
                                ty: 0.0,
                                xx: 1.0,
                                xy: 0.0,
                                yx: 0.0,
                                yy: 1.0,
                            },
                        },
                    ],
                },
            },
        ];

        a.textItem.contents = contents;
        await action.batchPlay(commands, {});
    });
};

const createSingleLineTextLayer = async (command) => {
    let options = command.options;

    await execute(async () => {
        let c = parseColor(options.textColor);

        let fontSize = convertFontSize(options.fontSize);

        let a = await app.activeDocument.createTextLayer({
            //blendMode: constants.BlendMode.DISSOLVE,//ignored
            textColor: c,
            //color:constants.LabelColors.BLUE,//ignored
            //opacity:50, //ignored
            //name: "layer name",//ignored
            contents: options.contents,
            fontSize: fontSize,
            fontName: options.fontName, //"ArialMT",
            position: options.position, //y is the baseline of the text. Not top left
        });

        //https://developer.adobe.com/photoshop/uxp/2022/ps_reference/classes/layer/

        a.blendMode = getBlendMode(options.blendMode);
        a.name = options.layerName;
        a.opacity = options.opacity;
    });
};

const createPixelLayer = async (command) => {
    let options = command.options;

    await execute(async () => {
        //let c = parseColor(options.textColor)

        let b = getBlendMode(options.blendMode);

        let a = await app.activeDocument.createPixelLayer({
            name: options.layerName,
            opacity: options.opacity,
            fillNeutral: options.fillNeutral,
            blendMode: b,
        });
    });
};


const getLayers = async (command) => {
    let out = await execute(async () => {
        let result = [];

        // Async recursive layer processor — uses batchPlay for text layers to get accurate font size
        const processLayers = async (layersList) => {
            let layersArray = [];

            for (let i = 0; i < layersList.length; i++) {
                let layer = layersList[i];
                let kind = layer.kind.toUpperCase();

                let layerInfo = {
                    name: layer.name,
                    type: kind,
                    id: layer.id,
                    isClippingMask: layer.isClippingMask,
                    opacity: Math.round(layer.opacity),
                    blendMode: layer.blendMode.toUpperCase(),
                };

                if (kind == constants.LayerKind.TEXT.toUpperCase()) {
                    // getLayers() runs after EVERY command (see main.js), so any single
                    // text layer with an unusual/mixed character style (color, size, ...)
                    // must never be allowed to throw out of here and take down every other
                    // command in the plugin. Degrade to a partial textInfo instead.
                    try {
                        let fontSize = 0;
                        let fontSizeUnit = "unknown";
                        let fontName = layer.textItem.characterStyle.font;
                        let textContent = layer.textItem.contents;

                        try {
                            // Use batchPlay GET to read font size with explicit units (avoids broken characterStyle.size)
                            const layerGetResult = await action.batchPlay([{
                                _obj: "get",
                                _target: [{_ref: "layer", _id: layer.id}]
                            }], {});
                            const textData = layerGetResult[0] && layerGetResult[0].textKey;
                            if (textData) {
                                const styleRanges = textData.textStyleRange || [];
                                const firstStyle = styleRanges.length > 0 ? styleRanges[0].textStyle : null;
                                const sizeDesc = firstStyle && firstStyle.size;
                                if (sizeDesc && sizeDesc._value != null) {
                                    fontSize = sizeDesc._value;
                                    fontSizeUnit = sizeDesc._unit || "unknown";
                                }
                                if (textData.textKey != null) {
                                    textContent = textData.textKey;
                                }
                            }
                        } catch (e) {
                            // Fallback: characterStyle.size with conversion
                            const rawSize = layer.textItem.characterStyle.size;
                            fontSize = convertFromPhotoshopFontSize(rawSize);
                        }

                        // characterStyle.color is null when the run has mixed colors across
                        // characters (Photoshop has no single uniform color to report).
                        let _c = layer.textItem.characterStyle.color;
                        let color = _c && _c.rgb ? {
                            red: Math.round(_c.rgb.red),
                            green: Math.round(_c.rgb.green),
                            blue: Math.round(_c.rgb.blue)
                        } : null;

                        const rawCharSize = layer.textItem.characterStyle.size;
                        layerInfo.textInfo = {
                            fontSize: fontSize,
                            fontSizeUnit: fontSizeUnit,
                            rawCharSize: rawCharSize,
                            rawCharSizePt: convertFromPhotoshopFontSize(rawCharSize),
                            fontName: fontName,
                            fontColor: color,
                            text: textContent,
                            isMultiLineText: layer.textItem.isParagraphText
                        };
                    } catch (e) {
                        layerInfo.textInfo = { text: layer.name, mixedStyle: true };
                    }
                }

                // Recurse into sublayers
                if (layer.layers && layer.layers.length > 0) {
                    layerInfo.layers = await processLayers(layer.layers);
                }

                layersArray.push(layerInfo);
            }

            return layersArray;
        };

        result = await processLayers(app.activeDocument.layers);
        return result;
    });

    return out;
};

const removeLayerMask = async (command) => {
    const options = command.options;

    const layerId = options.layerId;
    const layer = findLayer(layerId);

    if (!layer) {
        throw new Error(`removeLayerMask : Could not find layerId : ${layerId}`);
    }

    await execute(async () => {
        selectLayer(layer, true);

        let commands = [
            // Delete mask channel
            {
                _obj: "delete",
                _target: [
                    {
                        _enum: "channel",
                        _ref: "channel",
                        _value: "mask",
                    },
                ],
            },
        ];
        await action.batchPlay(commands, {});
    });
};

const addLayerMask = async (command) => {
    if (!hasActiveSelection()) {
        throw new Error("addLayerMask : Requires an active selection.");
    }

    const options = command.options;

    const layerId = options.layerId;
    const layer = findLayer(layerId);

    if (!layer) {
        throw new Error(`addLayerMask : Could not find layerId : ${layerId}`);
    }

    await execute(async () => {
        selectLayer(layer, true);

        let commands = [
            // Make
            {
                _obj: "make",
                at: {
                    _enum: "channel",
                    _ref: "channel",
                    _value: "mask",
                },
                new: {
                    _class: "channel",
                },
                using: {
                    _enum: "userMaskEnabled",
                    _value: "revealSelection",
                },
            },
        ];

        await action.batchPlay(commands, {});
    });
};

const harmonizeLayer = async (command) => {
    const options = command.options;

    const layerId = options.layerId;
    const newLayerName = options.newLayerName;
    const rasterizeLayer = options.rasterizeLayer;

    const layer = findLayer(layerId);

    if (!layer) {
        throw new Error(`harmonizeLayer : Could not find layerId : ${layerId}`);
    }

    await execute(async () => {
        selectLayer(layer, true);

        let commands = [
            {
                "_obj": "syntheticGenHarmonize",
                "_target": [
                    {
                        "_enum": "ordinal",
                        "_ref": "document",
                        "_value": "targetEnum"
                    }
                ],
                "documentID": 60,
                "layerID": 7,
                "prompt": "",
                "serviceID": "gen_harmonize",
                "serviceOptionsList": {
                    "clio": {
                        "_obj": "clio",
                        "dualCrop": true,
                        "gi_ADVANCED": "{\"enable_mts\":true}",
                        "gi_CONTENT_PRESERVE": 0,
                        "gi_CROP": false,
                        "gi_DILATE": false,
                        "gi_ENABLE_PROMPT_FILTER": true,
                        "gi_GUIDANCE": 6,
                        "gi_MODE": "ginp",
                        "gi_NUM_STEPS": -1,
                        "gi_PROMPT": "",
                        "gi_SEED": -1,
                        "gi_SIMILARITY": 0
                    },
                    "gen_harmonize": {
                        "_obj": "gen_harmonize",
                        "dualCrop": true,
                        "gi_SEED": -1
                    }
                },
                "workflow": "gen_harmonize",
                "workflowType": {
                    "_enum": "genWorkflow",
                    "_value": "gen_harmonize"
                },
                "workflow_to_active_service_identifier_map": {
                    "gen_harmonize": "gen_harmonize",
                    "generate_background": "clio3",
                    "generate_similar": "clio3",
                    "generativeUpscale": "fal_aura_sr",
                    "in_painting": "gen_harmonize",
                    "instruct_edit": "clio3",
                    "out_painting": "clio3",
                    "text_to_image": "clio3"
                }
            },

        ];


        console.log(rasterizeLayer)
        if(rasterizeLayer) {
            commands.push({
                _obj: "rasterizeLayer",
                _target: [
                    {
                        _enum: "ordinal",
                        _ref: "layer",
                        _value: "targetEnum",
                    },
                ],
            })
        }

        let o = await action.batchPlay(commands, {});
        let layerId = o[0].layerID;

        let l = findLayer(layerId);
        l.name = newLayerName;
    });
};

const getLayerImage = async (command) => {

    const options = command.options;
    const layerId = options.layerId;

    const layer = findLayer(layerId);

    if (!layer) {
        throw new Error(`harmonizeLayer : Could not find layerId : ${layerId}`);
    }

    let out = await execute(async () => {

        const pixelsOpt = {
            applyAlpha: true,
            layerID:layerId
        };
        
        const imgObj = await imaging.getPixels(pixelsOpt);

        const base64Data = await imaging.encodeImageData({
            imageData: imgObj.imageData,
            base64: true,
        });

        const result = {
            base64Image: base64Data,
            dataUrl: `data:image/jpeg;base64,${base64Data}`,
            width: imgObj.imageData.width,
            height: imgObj.imageData.height,
            colorSpace: imgObj.imageData.colorSpace,
            components: imgObj.imageData.components,
            format: "jpeg",
        };

        imgObj.imageData.dispose();
        return result;
    });

    return out;
};

const commandHandlers = {
    renameLayers,
    getLayerImage,
    harmonizeLayer,
    editTextLayer,
    exportLayersAsPng,
    removeLayerMask,
    addLayerMask,
    getLayers,
    scaleLayer,
    setLayerLocked,
    rotateLayer,
    flipLayer,
    deleteLayer,
    renameLayer,
    groupLayers,
    setLayerVisibility,
    translateLayer,
    setLayerProperties,
    duplicateLayer,
    flattenAllLayers,
    getLayerBounds,
    rasterizeLayer,
    moveLayer,
    createMultiLineTextLayer,
    createSingleLineTextLayer,
    createPixelLayer,
};

module.exports = {
    commandHandlers,
};
