-- =====================================================================================================================
-- Logística · Envíos SER (aprobado el 15/12/2026). Solo crea tablas nuevas con prefijo log_; no modifica tablas existentes.
--   log_clientes      directorio de clientes de mensajería: una fila por dirección (un cliente puede tener varias tiendas).
--                     Se llena desde Logística › Directorio de clientes › Cargar lista (Excel o CSV).
--   log_ser_destinos  destinos de SER (aunque todavía no tengan tarifa).
--   log_ser_tarifas   C$ por bulto sin IVA, por destino y tamaño. Sin fila = tarifa no conocida todavía.
--   log_ser_envios    cada renglón del formato que el mensajero entrega a SER. El envío lo paga la empresa.
--   log_gestiones     mandados de la empresa (banco, cheques, compras, aduana…); sus pantallas van con rutas y combustible.
--   log_configuracion valores del módulo (IVA de SER).
-- Para deshacer: DROP TABLE log_ser_envios, log_ser_tarifas, log_ser_destinos, log_clientes, log_gestiones, log_configuracion;
-- =====================================================================================================================

CREATE TABLE IF NOT EXISTS log_clientes (
  id          INT AUTO_INCREMENT PRIMARY KEY,
  nombre      VARCHAR(150) NOT NULL,
  direccion   VARCHAR(400) NULL,
  telefono    VARCHAR(60)  NULL,
  destino     VARCHAR(80)  NULL,                       -- destino habitual de esta dirección
  activo      TINYINT(1)   NOT NULL DEFAULT 1,
  actualizado_por VARCHAR(60) NULL,
  actualizado_en  DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  KEY idx_log_clientes_nombre (nombre)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS log_ser_destinos (
  destino     VARCHAR(80) NOT NULL PRIMARY KEY
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS log_ser_tarifas (
  destino     VARCHAR(80) NOT NULL,
  tamano      ENUM('PEQUENO','MEDIANO','GRANDE') NOT NULL,
  precio      DECIMAL(10,2) NOT NULL,                  -- C$ por bulto, sin IVA
  actualizado_por VARCHAR(60) NULL,
  actualizado_en  DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  PRIMARY KEY (destino, tamano)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS log_ser_envios (
  id          INT AUTO_INCREMENT PRIMARY KEY,
  fecha       DATE NOT NULL,                           -- fecha del formato (día que se entrega a SER)
  cliente_id  INT NULL,                                -- dirección del directorio que se escogió
  nombre      VARCHAR(150) NOT NULL,                   -- tal como sale en el formato
  direccion   VARCHAR(400) NULL,
  telefono    VARCHAR(60)  NULL,
  facturas    VARCHAR(150) NULL,                       -- '240534/240535/240537'
  destino     VARCHAR(80)  NOT NULL,
  tamano      ENUM('PEQUENO','MEDIANO','GRANDE') NOT NULL,
  bultos      INT NOT NULL DEFAULT 1,
  tarifa      DECIMAL(10,2) NULL,                      -- C$ por bulto sin IVA del día (vacía si no se conocía)
  iva_pct     DECIMAL(5,2) NOT NULL DEFAULT 15,
  direccion_cambiada TINYINT(1) NOT NULL DEFAULT 0,    -- distinta a la del directorio
  telefono_cambiado  TINYINT(1) NOT NULL DEFAULT 0,
  anulado     TINYINT(1) NOT NULL DEFAULT 0,
  registrado_por VARCHAR(60) NULL,
  registrado_en  DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  KEY idx_log_ser_envios_fecha (fecha),
  KEY idx_log_ser_envios_cliente (cliente_id)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS log_gestiones (
  id              INT AUTO_INCREMENT PRIMARY KEY,
  area            ENUM('GERENCIA','RRHH','TESORERIA','CONTABILIDAD','OTRA') NOT NULL,
  tipo            ENUM('BANCO','CHEQUE','COMPRA','ADUANA','ENTREGA_CLIENTE','OTRA') NOT NULL,
  descripcion     VARCHAR(255) NOT NULL,
  lugar           VARCHAR(200) NULL,
  fecha_requerida DATE NULL,
  solicitado_por  VARCHAR(60) NULL,
  solicitado_en   DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  parada_id       INT NULL,                            -- parada de la ruta donde se hizo
  estado          ENUM('PENDIENTE','EN_RUTA','HECHA','ANULADA') NOT NULL DEFAULT 'PENDIENTE',
  KEY idx_log_gestiones_estado (estado)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

CREATE TABLE IF NOT EXISTS log_configuracion (
  clave  VARCHAR(40)  NOT NULL PRIMARY KEY,
  valor  VARCHAR(100) NOT NULL
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4;

INSERT IGNORE INTO log_configuracion (clave, valor) VALUES ('iva_ser', '15');

-- Destinos y tarifas de la tabla «Ser Tarifas» (12/2026). Las celdas amarillas (no conocidas) no se insertan.
INSERT IGNORE INTO log_ser_destinos (destino) VALUES
('ABISINIA'),
('BOACO'),
('BOCAY'),
('CAMOAPA'),
('CHICHIGALPA'),
('CHINANDEGA'),
('CONDEGA'),
('CORINTO'),
('DARIO'),
('DIRIAMBA'),
('DIRIOMO'),
('EL JICARO'),
('EL VIEJO'),
('ESTELI'),
('GRANADA'),
('JALAPA'),
('JINOTEPE'),
('JUIGALPA'),
('LA CONCHA'),
('LA DALIA'),
('LA LIBERTAD CHONTALES'),
('LA PAZ CENTRO'),
('LEON'),
('MADERAS'),
('MALPAISILLO'),
('MASATEPE'),
('MASAYA'),
('MATAGALPA'),
('MOYOGALPA'),
('MUELLE DE LOS BUEYES'),
('NAGAROTE'),
('NANDAIME'),
('NINDIRI'),
('NIQUINOHOMO'),
('NUEVA GUINEA'),
('OCOTAL'),
('PALACAGUINA'),
('PANTASMA'),
('QUILALI'),
('RIO BLANCO'),
('RIVAS'),
('SAN JUAN DE RIO COCO'),
('SAN RAFAEL DEL SUR'),
('SAN SEBASTIAN DE YALI'),
('SEBACO'),
('SOMOTILLO'),
('SOMOTO'),
('TICUANTEPE'),
('TIPITAPA'),
('WASLALA'),
('WIWILI'),
('TISMA');

INSERT IGNORE INTO log_ser_tarifas (destino, tamano, precio) VALUES
('ABISINIA', 'GRANDE', 319.44),
('BOACO', 'PEQUENO', 111.80),
('BOACO', 'MEDIANO', 143.75),
('CHINANDEGA', 'PEQUENO', 111.80),
('CHINANDEGA', 'MEDIANO', 143.75),
('CORINTO', 'PEQUENO', 111.80),
('CORINTO', 'GRANDE', 191.66),
('DIRIAMBA', 'PEQUENO', 111.80),
('DIRIOMO', 'PEQUENO', 111.80),
('EL VIEJO', 'PEQUENO', 111.80),
('ESTELI', 'MEDIANO', 143.75),
('ESTELI', 'GRANDE', 191.66),
('GRANADA', 'PEQUENO', 111.80),
('GRANADA', 'MEDIANO', 143.75),
('GRANADA', 'GRANDE', 191.66),
('JALAPA', 'PEQUENO', 239.58),
('JALAPA', 'GRANDE', 319.14),
('JINOTEPE', 'PEQUENO', 111.80),
('JINOTEPE', 'GRANDE', 191.66),
('JUIGALPA', 'GRANDE', 191.66),
('LA PAZ CENTRO', 'GRANDE', 191.66),
('LEON', 'PEQUENO', 111.80),
('MASAYA', 'PEQUENO', 111.80),
('MATAGALPA', 'GRANDE', 191.66),
('MOYOGALPA', 'GRANDE', 279.51),
('NANDAIME', 'PEQUENO', 143.75),
('OCOTAL', 'PEQUENO', 111.80),
('OCOTAL', 'GRANDE', 191.66),
('PANTASMA', 'GRANDE', 319.44),
('QUILALI', 'MEDIANO', 239.58),
('RIO BLANCO', 'GRANDE', 239.58),
('RIVAS', 'PEQUENO', 111.80),
('RIVAS', 'GRANDE', 191.66),
('SAN JUAN DE RIO COCO', 'PEQUENO', 191.66),
('SAN JUAN DE RIO COCO', 'MEDIANO', 239.58),
('SAN RAFAEL DEL SUR', 'GRANDE', 191.66),
('SAN SEBASTIAN DE YALI', 'PEQUENO', 191.66),
('SAN SEBASTIAN DE YALI', 'GRANDE', 279.51),
('SEBACO', 'PEQUENO', 111.80),
('SEBACO', 'GRANDE', 191.66),
('SOMOTILLO', 'MEDIANO', 191.66),
('TICUANTEPE', 'PEQUENO', 111.80),
('WIWILI', 'MEDIANO', 239.58);
