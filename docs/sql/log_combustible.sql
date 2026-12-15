-- Logística · Combustible de los mensajeros.
-- Una sola persona (quien da las órdenes de combustible y coordina los envíos) registra todo:
--   log_vehiculos     catálogo: moto, K2700, etc. con su mensajero asignado (puede manejarlo otro) y si funciona el odómetro.
--   log_combustible   cada orden del talonario que da la gasolinera (número, fecha, producto, litros, precio, total)
--                     con el km del odómetro en ese momento (vacío si el odómetro no funciona) y la foto opcional.
--   log_recorridos    las gestiones que hizo cada mensajero en el día (entrega a cliente, SER, banco, aduana…) y para qué área.
--                     El gasto de combustible de cada vehículo en el período se reparte en partes iguales entre sus gestiones.
-- Los mensajeros se escriben por nombre (no necesitan usuario en el sistema).
-- Para deshacer: DROP TABLE log_recorridos, log_combustible, log_vehiculos;

CREATE TABLE IF NOT EXISTS log_vehiculos (
  id                INT AUTO_INCREMENT PRIMARY KEY,
  nombre            VARCHAR(60) NOT NULL,                       -- p. ej. "Moto Javier", "K2700"
  tipo              ENUM('MOTO','CAMION','CARRO','CAMIONETA','OTRO') NOT NULL DEFAULT 'MOTO',
  placa             VARCHAR(20) NOT NULL,
  mensajero         VARCHAR(80) NULL,                           -- asignado (en cada orden se puede poner otro)
  producto          ENUM('PLUS_91','PREMIUM_95','DIESEL','OTRO') NOT NULL DEFAULT 'PLUS_91',
  odometro_funciona TINYINT(1) NOT NULL DEFAULT 1,
  activo            TINYINT(1) NOT NULL DEFAULT 1,
  actualizado_por   VARCHAR(60) NULL,
  actualizado_en    DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP,
  UNIQUE KEY uq_log_vehiculos_placa (placa)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci;

CREATE TABLE IF NOT EXISTS log_combustible (
  id             INT AUTO_INCREMENT PRIMARY KEY,
  numero_orden   VARCHAR(20) NOT NULL,                          -- Nº impreso en el talonario de la gasolinera
  fecha          DATE NOT NULL,
  gasolinera     VARCHAR(80) NOT NULL,
  vehiculo_id    INT NOT NULL,
  mensajero      VARCHAR(80) NOT NULL,
  producto       ENUM('PLUS_91','PREMIUM_95','DIESEL','OTRO') NOT NULL,
  litros         DECIMAL(9,3) NULL,
  precio_litro   DECIMAL(9,2) NULL,
  monto          DECIMAL(12,2) NOT NULL,                        -- total de la orden, C$
  km             INT UNSIGNED NULL,                             -- odómetro al echar, vacío si no funciona
  foto           VARCHAR(200) NULL,                             -- ruta relativa a la carpeta de subidas
  nota           VARCHAR(200) NULL,
  anulado        TINYINT(1) NOT NULL DEFAULT 0,
  registrado_por VARCHAR(60) NULL,
  registrado_en  DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  UNIQUE KEY uq_log_combustible_orden (gasolinera, numero_orden),
  KEY idx_log_combustible_fecha (fecha),
  KEY idx_log_combustible_vehiculo (vehiculo_id, fecha),
  CONSTRAINT fk_log_combustible_vehiculo FOREIGN KEY (vehiculo_id) REFERENCES log_vehiculos (id)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci;

CREATE TABLE IF NOT EXISTS log_recorridos (
  id             INT AUTO_INCREMENT PRIMARY KEY,
  fecha          DATE NOT NULL,
  vehiculo_id    INT NOT NULL,
  mensajero      VARCHAR(80) NOT NULL,
  tipo           ENUM('ENTREGA_CLIENTE','SER','BANCO','CHEQUES','COMPRAS','ADUANA','OTRA') NOT NULL,
  area           ENUM('VENTAS','GERENCIA','RRHH','TESORERIA','CONTABILIDAD','OTRA') NOT NULL,
  lugar          VARCHAR(120) NULL,
  nota           VARCHAR(200) NULL,
  registrado_por VARCHAR(60) NULL,
  registrado_en  DATETIME NOT NULL DEFAULT CURRENT_TIMESTAMP,
  KEY idx_log_recorridos_fecha (fecha, vehiculo_id),
  CONSTRAINT fk_log_recorridos_vehiculo FOREIGN KEY (vehiculo_id) REFERENCES log_vehiculos (id)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_0900_ai_ci;
