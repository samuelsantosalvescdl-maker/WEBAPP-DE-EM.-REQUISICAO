const SPREADSHEET_ID = '1mc3nNSeW6GI2rXudQ30c2bzIlDtccheEdsTG85n_Y4g';
const PDF_FOLDER_ID = '1UzyIn1fsiVIatfgQQK-GyGIeJI4Z-AFs';
const NAMED_RANGE_AREA = 'AREA_TRANS';
const NAMED_RANGE_REQ = 'REQ';

function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Registro de Envio')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getInitialData() {
  try {
    const areaOptions = getAreaOptions_();
    return ok_('Dados iniciais carregados.', { areaOptions: areaOptions });
  } catch (err) {
    return fail_('Falha ao carregar dados iniciais.', err);
  }
}

function getNriOptions(areaTrans) {
  try {
    if (!areaTrans) {
      return fail_('Área de transferência é obrigatória.');
    }

    const reqRows = getReqRows_();
    const nriStats = {};

    reqRows.forEach(function(row) {
      const nri = toTrimmedString_(row[0]); // A
      if (!nri) return;

      if (!nriStats[nri]) {
        nriStats[nri] = {
          areaMatches: false,
          hasAnyJFilled: false
        };
      }

      const rowArea = toTrimmedString_(row[6]); // G
      const rowJ = toTrimmedString_(row[9]); // J

      if (rowArea === areaTrans) {
        nriStats[nri].areaMatches = true;
      }

      if (rowJ !== '') {
        nriStats[nri].hasAnyJFilled = true;
      }
    });

    const nriOptions = Object.keys(nriStats).filter(function(nri) {
      return nriStats[nri].areaMatches && !nriStats[nri].hasAnyJFilled;
    });

    return ok_('NRIs carregados com sucesso.', { nriOptions: nriOptions });
  } catch (err) {
    return fail_('Falha ao carregar NRIs.', err);
  }
}

function getReqItemsByNri(nri) {
  try {
    if (!nri) {
      return fail_('NRI é obrigatório.');
    }

    const reqRows = getReqRows_();
    const items = [];

    reqRows.forEach(function(row, idx) {
      const rowNri = toTrimmedString_(row[0]); // A
      if (rowNri !== nri) return;

      items.push({
        rowIndexInNamedRange: idx + 1,
        cod: row[1], // B
        nome: row[2], // C
        un: row[3], // D
        multiplo: row[7], // H
        pedidoAtual: row[9] // J
      });
    });

    return ok_('Itens do NRI carregados.', { items: items });
  } catch (err) {
    return fail_('Falha ao carregar itens do NRI.', err);
  }
}

function registerEnvio(payload) {
  let lock = null;

  try {
    try {
      // Prioriza document lock (requisito), mas em Web App standalone ele pode não estar disponível.
      lock = LockService.getDocumentLock();
      lock.waitLock(30000);
    } catch (docLockErr) {
      lock = LockService.getScriptLock();
      lock.waitLock(30000);
      Logger.log('Fallback para ScriptLock em registerEnvio: ' + docLockErr);
    }

    if (!payload) {
      return fail_('Payload obrigatório para registrar envio.');
    }

    const areaTrans = toTrimmedString_(payload.areaTrans);
    const nri = toTrimmedString_(payload.nri);
    const items = Array.isArray(payload.items) ? payload.items : [];

    if (!areaTrans || !nri) {
      return fail_('Área de transferência e NRI são obrigatórios.');
    }
    if (items.length === 0) {
      return fail_('Nenhum item enviado para registro.');
    }

    const serializationErrors = findUnsupportedTypes_(payload);
    if (serializationErrors.length > 0) {
      return fail_('Payload contém tipo não suportado.', serializationErrors);
    }

    const validatedItems = validatePayloadItems_(items);
    if (!validatedItems.ok) {
      Logger.log('Payload inválido: ' + JSON.stringify(validatedItems.errors));
      return fail_('Payload inválido.', validatedItems.errors);
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const reqRange = ss.getRangeByName(NAMED_RANGE_REQ);
    if (!reqRange) {
      return fail_('Intervalo nomeado REQ não encontrado.');
    }

    const reqValues = reqRange.getValues();
    const integrityErrors = [];

    validatedItems.value.forEach(function(item, idx) {
      const offset = item.rowIndexInNamedRange - 1;
      if (offset < 0 || offset >= reqValues.length) {
        integrityErrors.push('Item #' + (idx + 1) + ' com rowIndexInNamedRange fora do intervalo REQ.');
        return;
      }

      const rowNri = toTrimmedString_(reqValues[offset][0]); // A
      if (rowNri !== nri) {
        integrityErrors.push(
          'Item #' + (idx + 1) + ' fora do NRI selecionado. Esperado: ' + nri + ', encontrado na linha: ' + rowNri
        );
        return;
      }

      reqValues[offset][9] = item.pedido; // J
    });

    if (integrityErrors.length > 0) {
      return fail_('Item fora do NRI/offset inválido.', integrityErrors);
    }

    const jValues = reqValues.map(function(row) {
      return [row[9]];
    });

    reqRange.offset(0, 9, reqRange.getNumRows(), 1).setValues(jValues);

    const pdfResult = createAndStorePdf_({
      areaTrans: areaTrans,
      nri: nri,
      items: validatedItems.value
    });

    return ok_('Envio registrado com sucesso.', {
      pdfUrl: pdfResult.url,
      pdfFileId: pdfResult.fileId,
      pdfName: pdfResult.name,
      sharingWarning: pdfResult.sharingWarning || ''
    });
  } catch (err) {
    return fail_('Falha ao registrar envio.', err);
  } finally {
    if (lock) {
      lock.releaseLock();
    }
  }
}

function getAreaOptions_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const areaRange = ss.getRangeByName(NAMED_RANGE_AREA);
  if (!areaRange) {
    throw new Error('Intervalo nomeado AREA_TRANS não encontrado.');
  }

  return areaRange.getValues()
    .map(function(row) { return toTrimmedString_(row[0]); })
    .filter(function(value) { return value !== ''; });
}

function getReqRows_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const reqRange = ss.getRangeByName(NAMED_RANGE_REQ);
  if (!reqRange) {
    throw new Error('Intervalo nomeado REQ não encontrado.');
  }
  return reqRange.getValues();
}

function validatePayloadItems_(items) {
  const errors = [];
  const rowIndexSet = {};

  const validated = items.map(function(item, idx) {
    const nome = toTrimmedString_(item.nome);
    const cod = toTrimmedString_(item.cod);
    const un = toTrimmedString_(item.un);
    const hasException = Boolean(item.exceptionActive);
    const multiplo = normalizeNumber_(item.multiplo);
    const pedido = normalizeNumber_(item.pedido);
    const rowIdx = Number(item.rowIndexInNamedRange);

    if (!Number.isInteger(rowIdx) || rowIdx < 1) {
      errors.push('Item #' + (idx + 1) + ' com rowIndexInNamedRange inválido.');
    }

    if (rowIndexSet[rowIdx]) {
      errors.push('rowIndexInNamedRange duplicado no payload: ' + rowIdx);
    }
    rowIndexSet[rowIdx] = true;

    if (!Object.prototype.hasOwnProperty.call(item, 'pedido')) {
      errors.push('Item #' + (idx + 1) + ' sem valor de Pedido.');
    }

    if (pedido === null || Number.isNaN(pedido)) {
      errors.push('Item #' + (idx + 1) + ' possui Pedido inválido.');
    } else {
      const pedidoValidation = validatePedido_(pedido, multiplo, hasException);
      if (!pedidoValidation.valid) {
        errors.push('Item #' + (idx + 1) + ': ' + pedidoValidation.message);
      }
    }

    return {
      rowIndexInNamedRange: rowIdx,
      cod: cod,
      nome: nome,
      un: un,
      multiplo: multiplo,
      pedido: pedido,
      exceptionActive: hasException
    };
  });

  if (errors.length > 0) {
    return { ok: false, errors: errors };
  }
  return { ok: true, value: validated };
}

function validatePedido_(pedido, multiplo, exceptionActive) {
  if (pedido < 0) {
    return { valid: false, message: 'Pedido não pode ser negativo.' };
  }

  if (!hasMaxThreeDecimals_(pedido)) {
    return { valid: false, message: 'Pedido deve ter no máximo 3 casas decimais.' };
  }

  if (multiplo === null || Number.isNaN(multiplo) || multiplo === 0) {
    return { valid: true };
  }

  if (multiplo < 0) {
    return { valid: false, message: 'Múltiplo inválido (negativo) na base.' };
  }

  const ratio = pedido / multiplo;
  const isIntegerMultiple = Math.abs(ratio - Math.round(ratio)) < 1e-9;

  if (!isIntegerMultiple && !exceptionActive) {
    return { valid: false, message: 'Pedido deve ser múltiplo de ' + multiplo + '.' };
  }

  return { valid: true };
}

function findUnsupportedTypes_(value) {
  const errors = [];
  const seen = [];

  function walk(current, path) {
    if (current === null) return;

    const currentType = typeof current;
    if (currentType === 'function' || currentType === 'undefined' || currentType === 'symbol' || currentType === 'bigint') {
      errors.push(path + ': tipo não suportado (' + currentType + ')');
      return;
    }

    if (Object.prototype.toString.call(current) === '[object Date]') {
      errors.push(path + ': tipo não suportado (Date)');
      return;
    }

    if (currentType !== 'object') return;

    if (seen.indexOf(current) !== -1) {
      errors.push(path + ': referência circular não suportada');
      return;
    }
    seen.push(current);

    if (Array.isArray(current)) {
      current.forEach(function(entry, idx) {
        walk(entry, path + '[' + idx + ']');
      });
      return;
    }

    Object.keys(current).forEach(function(key) {
      walk(current[key], path + '.' + key);
    });
  }

  walk(value, 'payload');
  return errors;
}

function createAndStorePdf_(data) {
  const props = PropertiesService.getScriptProperties();
  const propertyKey = 'LAST_PDF_FILE_ID_' + data.nri;
  const oldFileId = props.getProperty(propertyKey);
  const baseName = 'Requisição - ' + data.nri;
  const exactName = baseName + '.pdf';
  const warnings = [];

  Logger.log('[PDF] propertyKey=' + propertyKey + ', oldFileId=' + oldFileId);

  function tryDeleteFile_(fileId, sourceLabel) {
    if (!fileId) return false;

    try {
      if (typeof Drive !== 'undefined' && Drive.Files && typeof Drive.Files.remove === 'function') {
        Drive.Files.remove(fileId);
        Logger.log('[PDF] Arquivo removido via Drive.Files.remove (' + sourceLabel + '): ' + fileId);
        return true;
      }
    } catch (advancedErr) {
      Logger.log('[PDF] Falha ao remover via Drive.Files.remove (' + sourceLabel + '): ' + fileId + ' | ' + advancedErr);
    }

    try {
      DriveApp.getFileById(fileId).setTrashed(true);
      Logger.log('[PDF] Arquivo enviado para lixeira via DriveApp.setTrashed (' + sourceLabel + '): ' + fileId);
      return true;
    } catch (trashErr) {
      Logger.log('[PDF] Falha ao remover arquivo (' + sourceLabel + '): ' + fileId + ' | ' + trashErr);
      warnings.push('Não foi possível remover arquivo antigo (' + sourceLabel + ').');
      return false;
    }
  }

  // Camada 1: exclusão pelo ID salvo em propriedade.
  if (oldFileId) {
    tryDeleteFile_(oldFileId, 'property');
  }

  // Camada 2: fallback forte por nome, apenas na pasta destino.
  let deletedByNameCount = 0;
  try {
    const folderForCleanup = DriveApp.getFolderById(PDF_FOLDER_ID);
    const files = folderForCleanup.getFiles();
    while (files.hasNext()) {
      const file = files.next();
      const candidateName = file.getName();
      if (candidateName === exactName || candidateName.indexOf(baseName) === 0) {
        const removed = tryDeleteFile_(file.getId(), 'name-fallback');
        if (removed) deletedByNameCount++;
      }
    }
  } catch (cleanupErr) {
    Logger.log('[PDF] Falha na varredura por nome na pasta destino: ' + cleanupErr);
    warnings.push('Não foi possível concluir limpeza por nome dos PDFs antigos.');
  }
  Logger.log('[PDF] Quantidade removida por fallback de nome: ' + deletedByNameCount);

  const template = HtmlService.createTemplateFromFile('pdf_template');
  template.areaTrans = data.areaTrans;
  template.nri = data.nri;
  template.items = data.items;

  const html = template.evaluate().getContent();
  const pdfBlob = Utilities.newBlob(html, 'text/html', 'tmp.html').getAs('application/pdf');
  pdfBlob.setName(exactName);

  const folder = DriveApp.getFolderById(PDF_FOLDER_ID);
  const createdFile = folder.createFile(pdfBlob).setName(exactName);

  let sharingWarning = '';
  try {
    createdFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (shareErr) {
    sharingWarning = 'Não foi possível aplicar compartilhamento público. URL retornada com permissões padrão.';
    Logger.log('Falha ao aplicar compartilhamento ANYONE_WITH_LINK: ' + shareErr);
  }

  props.setProperty(propertyKey, createdFile.getId());
  Logger.log('[PDF] Novo arquivo criado: id=' + createdFile.getId() + ', name=' + createdFile.getName());

  return {
    fileId: createdFile.getId(),
    name: createdFile.getName(),
    url: createdFile.getUrl(),
    sharingWarning: sharingWarning,
    deletionWarning: warnings.join(' ')
  };
}

function normalizeNumber_(value) {
  if (value === null || value === undefined || value === '') return null;
  if (typeof value === 'number') return value;

  const cleaned = String(value).trim().replace(',', '.');
  if (cleaned === '') return null;

  const num = Number(cleaned);
  return Number.isNaN(num) ? NaN : num;
}

function hasMaxThreeDecimals_(num) {
  return Math.abs(num * 1000 - Math.round(num * 1000)) < 1e-9;
}

function toTrimmedString_(value) {
  if (value === null || value === undefined) return '';
  return String(value).trim();
}

function ok_(message, details) {
  return {
    ok: true,
    message: message || 'Sucesso.',
    details: details || {}
  };
}

function fail_(message, err) {
  let details = err;
  if (err instanceof Error) {
    details = { name: err.name, message: err.message, stack: err.stack };
  }

  return {
    ok: false,
    message: message || 'Falha.',
    details: details || {}
  };
}
