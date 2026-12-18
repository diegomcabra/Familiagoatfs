import React, { useState, useEffect, useMemo, useCallback, useRef } from "react";
import { createPortal } from "react-dom";
import { supabase, supabaseConfigured } from "./supabaseClient";
import * as XLSX from "xlsx";

/* ============ DATOS INICIALES (desde Familia_Goat.xlsx) ============ */
const INSUMOS_INICIALES = [{"id": "INS001", "nombre": "Nuez Pelada Mariposa Extra Light", "costo": 16605.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS002", "nombre": "Nuez de Pecan Partida", "costo": 25300.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS003", "nombre": "Avellanas Peladas Grandes - Origen Turquía", "costo": 35100.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS004", "nombre": "Almendra Pelada Non Pareil GRANDE 25/27 - Chile", "costo": 23985.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS005", "nombre": "Castaña de Cajú Natural W4 - Origen Brasil", "costo": 18900.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS006", "nombre": "Chips de Banana Deshidroazucaradas", "costo": 9880.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS007", "nombre": "Pistachos pelados naturales", "costo": 57710.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS008", "nombre": "Maní Tostado Sin Sal Bolsa", "costo": 2400.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS009", "nombre": "Mani repelado tostado con sal", "costo": 2375.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS010", "nombre": "Mani Japones crocante", "costo": 3000.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS011", "nombre": "Castañas de caju tostadas y saladas", "costo": 19989.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS012", "nombre": "Habas Fritas Saladas", "costo": 12272.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS013", "nombre": "Maiz crocante original", "costo": 10104.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS014", "nombre": "Castañas de Para entera Natural", "costo": 34850.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS015", "nombre": "Arándanos Rojos CHILE (Fruta desecada)", "costo": 15195.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS016", "nombre": "Pasas de uva negras Jumbo", "costo": 5690.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS017", "nombre": "Pasas de uva rubias", "costo": 7380.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS018", "nombre": "Gotas de Chocolate", "costo": 4799.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS019", "nombre": "Coco en Escamas (Sin marca)", "costo": 14200.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS020", "nombre": "Castañas de caju tostadas", "costo": 20500.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS022", "nombre": "Oregano Nacional", "costo": 4800.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS023", "nombre": "Aji molido", "costo": 4799.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS024", "nombre": "Provenzal", "costo": 4999.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS025", "nombre": "Pimenton Ahumado", "costo": 4599.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS026", "nombre": "Hongos Secos Boletus", "costo": 29375.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS027", "nombre": "Tomates Secos PREMIUM", "costo": 14714.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS028", "nombre": "Semilla de Zapallo Pelada AAA - SUPER PREMIUM (Sin marca)", "costo": 13400.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS029", "nombre": "Semilla de Girasol Pelado PREMIUM", "costo": 3600.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS030", "nombre": "Ajo Granulado Blanco Standard", "costo": 8500.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS031", "nombre": "Canela Rama", "costo": 22000.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS032", "nombre": "Sal marina finas hierbas ahumada (sin tacc) Dicomere 450gr", "costo": 1535.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS034", "nombre": "Etiquetas 4 cm", "costo": 211.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS035", "nombre": "Etiquetas 5 cm", "costo": 211.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS036", "nombre": "Etiquetas 7 cm", "costo": 211.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS037", "nombre": "Bolsa Doypack Metalizado 20x30", "costo": 314.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS038", "nombre": "Bolsa Doypack Metalizado 16X24", "costo": 345.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS039", "nombre": "Bolsa Doypack Metalizado 10X15 + 3CM", "costo": 124.8, "stockActual": 0, "stockMinimo": 0}, {"id": "INS040", "nombre": "Bolsa Doypack 13x22 Kraft", "costo": 220.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS041", "nombre": "Bolsa Doypack 13x25 Metalizado", "costo": 200.0, "stockActual": 0, "stockMinimo": 0}, {"id": "INS042", "nombre": "Bolsa Doypack 12x20 Metalizado", "costo": 152.0, "stockActual": 0, "stockMinimo": 0}];

const PRODUCTOS_INICIALES = [{"id": "PR001", "nombre": "Mix GOAT Clásico 1kg", "categoria": "Mixes Especiales", "precio": 29800, "stock": 0}, {"id": "PR002", "nombre": "Mix GOAT Clásico 500g", "categoria": "Mixes Especiales", "precio": 15900, "stock": 0}, {"id": "PR003", "nombre": "Mix GOAT Clásico 250g", "categoria": "Mixes Especiales", "precio": 8200, "stock": 0}, {"id": "PR004", "nombre": "Mix GOAT Clásico 100g", "categoria": "Mixes Especiales", "precio": 4400, "stock": 0}, {"id": "PR005", "nombre": "Mix GOAT Clásico Chocolate 1kg", "categoria": "Mixes Especiales", "precio": 29800, "stock": 0}, {"id": "PR006", "nombre": "Mix GOAT Clásico Chocolate 500g", "categoria": "Mixes Especiales", "precio": 15900, "stock": 0}, {"id": "PR007", "nombre": "Mix GOAT Clásico Chocolate 250g", "categoria": "Mixes Especiales", "precio": 8200, "stock": 0}, {"id": "PR008", "nombre": "Mix GOAT Clásico Chocolate 100g", "categoria": "Mixes Especiales", "precio": 4400, "stock": 0}, {"id": "PR009", "nombre": "Mix GOAT Premium Pistacho 1kg", "categoria": "Mixes Especiales", "precio": 39100, "stock": 0}, {"id": "PR010", "nombre": "Mix GOAT Premium Pistacho 500g", "categoria": "Mixes Especiales", "precio": 20600, "stock": 0}, {"id": "PR011", "nombre": "Mix GOAT Premium Pistacho 250g", "categoria": "Mixes Especiales", "precio": 11300, "stock": 0}, {"id": "PR012", "nombre": "Mix GOAT Premium Pistacho 100g", "categoria": "Mixes Especiales", "precio": 5100, "stock": 0}, {"id": "PR013", "nombre": "Mix GOAT Premium Pecan 1kg", "categoria": "Mixes Especiales", "precio": 33900, "stock": 0}, {"id": "PR014", "nombre": "Mix GOAT Premium Pecan 500g", "categoria": "Mixes Especiales", "precio": 18500, "stock": 0}, {"id": "PR015", "nombre": "Mix GOAT Premium Pecan 250g", "categoria": "Mixes Especiales", "precio": 9700, "stock": 0}, {"id": "PR016", "nombre": "Mix GOAT Premium Pecan 100g", "categoria": "Mixes Especiales", "precio": 4400, "stock": 0}, {"id": "PR017", "nombre": "Mix GOAT Premium Arándanos 1kg", "categoria": "Mixes Especiales", "precio": 29800, "stock": 0}, {"id": "PR018", "nombre": "Mix GOAT Premium Arándanos 500g", "categoria": "Mixes Especiales", "precio": 15900, "stock": 0}, {"id": "PR019", "nombre": "Mix GOAT Premium Arándanos 250g", "categoria": "Mixes Especiales", "precio": 8200, "stock": 0}, {"id": "PR020", "nombre": "Mix GOAT Premium Arándanos 100g", "categoria": "Mixes Especiales", "precio": 3900, "stock": 0}, {"id": "PR021", "nombre": "Mix GOAT Energético 1kg", "categoria": "Mixes Especiales", "precio": 31900, "stock": 0}, {"id": "PR022", "nombre": "Mix GOAT Energético 500g", "categoria": "Mixes Especiales", "precio": 17500, "stock": 0}, {"id": "PR023", "nombre": "Mix GOAT Energético 250g", "categoria": "Mixes Especiales", "precio": 8700, "stock": 0}, {"id": "PR024", "nombre": "Mix GOAT Energético 100g", "categoria": "Mixes Especiales", "precio": 4100, "stock": 0}, {"id": "PR025", "nombre": "Mix GOAT Almendra y Coco 1kg", "categoria": "Mixes Especiales", "precio": 19500, "stock": 0}, {"id": "PR026", "nombre": "Mix GOAT Almendra y Coco 500g", "categoria": "Mixes Especiales", "precio": 10800, "stock": 0}, {"id": "PR027", "nombre": "Mix GOAT Almendra y Coco 250g", "categoria": "Mixes Especiales", "precio": 5600, "stock": 0}, {"id": "PR028", "nombre": "Mix GOAT Almendra y Coco 100g", "categoria": "Mixes Especiales", "precio": 3000, "stock": 0}, {"id": "PR029", "nombre": "Mix GOAT Coco 1kg", "categoria": "Mixes Especiales", "precio": 17500, "stock": 0}, {"id": "PR030", "nombre": "Mix GOAT Coco 500g", "categoria": "Mixes Especiales", "precio": 9200, "stock": 0}, {"id": "PR031", "nombre": "Mix GOAT Coco 250g", "categoria": "Mixes Especiales", "precio": 5100, "stock": 0}, {"id": "PR032", "nombre": "Mix GOAT Coco 100g", "categoria": "Mixes Especiales", "precio": 2500, "stock": 0}, {"id": "PR033", "nombre": "Mix GOAT Cervecero 1kg", "categoria": "Mixes Especiales", "precio": 18500, "stock": 0}, {"id": "PR034", "nombre": "Mix GOAT Cervecero 500g", "categoria": "Mixes Especiales", "precio": 10000, "stock": 0}, {"id": "PR035", "nombre": "Mix GOAT Cervecero 250g", "categoria": "Mixes Especiales", "precio": 5100, "stock": 0}, {"id": "PR036", "nombre": "Mix GOAT Cervecero 100g", "categoria": "Mixes Especiales", "precio": 3000, "stock": 0}, {"id": "PR037", "nombre": "Mix GOAT Cervecero Japonés 1kg", "categoria": "Mixes Especiales", "precio": 18500, "stock": 0}, {"id": "PR038", "nombre": "Mix GOAT Cervecero Japonés 500g", "categoria": "Mixes Especiales", "precio": 10000, "stock": 0}, {"id": "PR039", "nombre": "Mix GOAT Cervecero Japonés 250g", "categoria": "Mixes Especiales", "precio": 5100, "stock": 0}, {"id": "PR040", "nombre": "Mix GOAT Cervecero Japonés 100g", "categoria": "Mixes Especiales", "precio": 3000, "stock": 0}, {"id": "PR041", "nombre": "Almendra Pelada Non Pareil Grande 1kg", "categoria": "Frutos Secos Individuales", "precio": 33900, "stock": 0}, {"id": "PR042", "nombre": "Almendra Pelada Non Pareil Grande 500g", "categoria": "Frutos Secos Individuales", "precio": 17500, "stock": 0}, {"id": "PR043", "nombre": "Almendra Pelada Non Pareil Grande 250g", "categoria": "Frutos Secos Individuales", "precio": 9200, "stock": 0}, {"id": "PR044", "nombre": "Almendra Pelada Non Pareil Grande 100g", "categoria": "Frutos Secos Individuales", "precio": 4100, "stock": 0}, {"id": "PR045", "nombre": "Nuez Pelada Mariposa Extra Light 1kg", "categoria": "Frutos Secos Individuales", "precio": 25700, "stock": 0}, {"id": "PR046", "nombre": "Nuez Pelada Mariposa Extra Light 500g", "categoria": "Frutos Secos Individuales", "precio": 13900, "stock": 0}, {"id": "PR047", "nombre": "Nuez Pelada Mariposa Extra Light 250g", "categoria": "Frutos Secos Individuales", "precio": 7200, "stock": 0}, {"id": "PR048", "nombre": "Nuez Pelada Mariposa Extra Light 100g", "categoria": "Frutos Secos Individuales", "precio": 3600, "stock": 0}, {"id": "PR049", "nombre": "Nuez de Pecan Partida 1kg", "categoria": "Frutos Secos Individuales", "precio": 38100, "stock": 0}, {"id": "PR050", "nombre": "Nuez de Pecan Partida 500g", "categoria": "Frutos Secos Individuales", "precio": 20000, "stock": 0}, {"id": "PR051", "nombre": "Nuez de Pecan Partida 250g", "categoria": "Frutos Secos Individuales", "precio": 10300, "stock": 0}, {"id": "PR052", "nombre": "Nuez de Pecan Partida 100g", "categoria": "Frutos Secos Individuales", "precio": 4300, "stock": 0}, {"id": "PR053", "nombre": "Pistacho pelado sin sal 1kg", "categoria": "Frutos Secos Individuales", "precio": 72100, "stock": 0}, {"id": "PR054", "nombre": "Pistacho pelado sin sal 500g", "categoria": "Frutos Secos Individuales", "precio": 38100, "stock": 0}, {"id": "PR055", "nombre": "Pistacho pelado sin sal 250g", "categoria": "Frutos Secos Individuales", "precio": 19500, "stock": 0}, {"id": "PR056", "nombre": "Pistacho pelado sin sal 100g", "categoria": "Frutos Secos Individuales", "precio": 8200, "stock": 0}, {"id": "PR057", "nombre": "Castaña de Cajú Natural 1kg", "categoria": "Frutos Secos Individuales", "precio": 28800, "stock": 0}, {"id": "PR058", "nombre": "Castaña de Cajú Natural 500g", "categoria": "Frutos Secos Individuales", "precio": 15400, "stock": 0}, {"id": "PR059", "nombre": "Castaña de Cajú Natural 250g", "categoria": "Frutos Secos Individuales", "precio": 8200, "stock": 0}, {"id": "PR060", "nombre": "Castaña de Cajú Natural 100g", "categoria": "Frutos Secos Individuales", "precio": 3600, "stock": 0}, {"id": "PR061", "nombre": "Castañas de caju tostadas 1kg", "categoria": "Frutos Secos Individuales", "precio": 29800, "stock": 0}, {"id": "PR062", "nombre": "Castañas de caju tostadas 500g", "categoria": "Frutos Secos Individuales", "precio": 15900, "stock": 0}, {"id": "PR063", "nombre": "Castañas de caju tostadas 250g", "categoria": "Frutos Secos Individuales", "precio": 8200, "stock": 0}, {"id": "PR064", "nombre": "Castañas de caju tostadas 100g", "categoria": "Frutos Secos Individuales", "precio": 3300, "stock": 0}, {"id": "PR065", "nombre": "Castañas de caju tostadas y saladas 1kg", "categoria": "Frutos Secos Individuales", "precio": 29800, "stock": 0}, {"id": "PR066", "nombre": "Castañas de caju tostadas y saladas 500g", "categoria": "Frutos Secos Individuales", "precio": 15900, "stock": 0}, {"id": "PR067", "nombre": "Castañas de caju tostadas y saladas 250g", "categoria": "Frutos Secos Individuales", "precio": 8200, "stock": 0}, {"id": "PR068", "nombre": "Castañas de caju tostadas y saladas 100g", "categoria": "Frutos Secos Individuales", "precio": 3300, "stock": 0}, {"id": "PR069", "nombre": "Maní Tostado Sin Sal Bolsa 1kg", "categoria": "Frutos Secos Individuales", "precio": 5100, "stock": 0}, {"id": "PR070", "nombre": "Maní Tostado Sin Sal Bolsa 500g", "categoria": "Frutos Secos Individuales", "precio": 2900, "stock": 0}, {"id": "PR071", "nombre": "Maní Tostado Sin Sal Bolsa 250g", "categoria": "Frutos Secos Individuales", "precio": 1800, "stock": 0}, {"id": "PR072", "nombre": "Maní Tostado Sin Sal Bolsa 100g", "categoria": "Frutos Secos Individuales", "precio": 1100, "stock": 0}, {"id": "PR073", "nombre": "Maní Japones 1kg", "categoria": "Frutos Secos Individuales", "precio": 5400, "stock": 0}, {"id": "PR074", "nombre": "Maní Japones 500g", "categoria": "Frutos Secos Individuales", "precio": 3000, "stock": 0}, {"id": "PR075", "nombre": "Maní Japones 250g", "categoria": "Frutos Secos Individuales", "precio": 1900, "stock": 0}, {"id": "PR076", "nombre": "Maní Japones 100g", "categoria": "Frutos Secos Individuales", "precio": 1200, "stock": 0}, {"id": "PR077", "nombre": "Maní Tostado con sal 1kg", "categoria": "Frutos Secos Individuales", "precio": 5100, "stock": 0}, {"id": "PR078", "nombre": "Maní Tostado con sal 500g", "categoria": "Frutos Secos Individuales", "precio": 2900, "stock": 0}, {"id": "PR079", "nombre": "Maní Tostado con sal 250g", "categoria": "Frutos Secos Individuales", "precio": 1800, "stock": 0}, {"id": "PR080", "nombre": "Maní Tostado con sal 100g", "categoria": "Frutos Secos Individuales", "precio": 1100, "stock": 0}, {"id": "PR081", "nombre": "Arándanos Rojos CHILE 1kg", "categoria": "Frutos Secos Individuales", "precio": 22600, "stock": 0}, {"id": "PR082", "nombre": "Arándanos Rojos CHILE 500g", "categoria": "Frutos Secos Individuales", "precio": 12300, "stock": 0}, {"id": "PR083", "nombre": "Arándanos Rojos CHILE 250g", "categoria": "Frutos Secos Individuales", "precio": 6600, "stock": 0}, {"id": "PR084", "nombre": "Arándanos Rojos CHILE 100g", "categoria": "Frutos Secos Individuales", "precio": 2900, "stock": 0}, {"id": "PR085", "nombre": "Pasas de uva negras Jumbo 1kg", "categoria": "Frutos Secos Individuales", "precio": 9200, "stock": 0}, {"id": "PR086", "nombre": "Pasas de uva negras Jumbo 500g", "categoria": "Frutos Secos Individuales", "precio": 5100, "stock": 0}, {"id": "PR087", "nombre": "Pasas de uva negras Jumbo 250g", "categoria": "Frutos Secos Individuales", "precio": 2900, "stock": 0}, {"id": "PR088", "nombre": "Pasas de uva negras Jumbo 100g", "categoria": "Frutos Secos Individuales", "precio": 1500, "stock": 0}, {"id": "PR089", "nombre": "Pasas de uva rubias 1kg", "categoria": "Frutos Secos Individuales", "precio": 11300, "stock": 0}, {"id": "PR090", "nombre": "Pasas de uva rubias 500g", "categoria": "Frutos Secos Individuales", "precio": 6300, "stock": 0}, {"id": "PR091", "nombre": "Pasas de uva rubias 250g", "categoria": "Frutos Secos Individuales", "precio": 3500, "stock": 0}, {"id": "PR092", "nombre": "Pasas de uva rubias 100g", "categoria": "Frutos Secos Individuales", "precio": 1700, "stock": 0}, {"id": "PR093", "nombre": "Chips de Banana 1kg", "categoria": "Frutos Secos Individuales", "precio": 15400, "stock": 0}, {"id": "PR094", "nombre": "Chips de Banana 500g", "categoria": "Frutos Secos Individuales", "precio": 8700, "stock": 0}, {"id": "PR095", "nombre": "Chips de Banana 250g", "categoria": "Frutos Secos Individuales", "precio": 4600, "stock": 0}, {"id": "PR096", "nombre": "Chips de Banana 100g", "categoria": "Frutos Secos Individuales", "precio": 2200, "stock": 0}, {"id": "PR099", "nombre": "Provenzal GOAT 100g", "categoria": "Especias y Semillas", "precio": 1300, "stock": 0}, {"id": "PR100", "nombre": "Aji molido GOAT 50g", "categoria": "Especias y Semillas", "precio": 1300, "stock": 0}, {"id": "PR101", "nombre": "Oregano Nacional 25g", "categoria": "Especias y Semillas", "precio": 800, "stock": 0}, {"id": "PR102", "nombre": "Semilla de Zapallo Pelada GOAT 100g", "categoria": "Especias y Semillas", "precio": 2600, "stock": 0}, {"id": "PR103", "nombre": "Semilla de Girasol Pelado 100g", "categoria": "Especias y Semillas", "precio": 1200, "stock": 0}, {"id": "PR104", "nombre": "Hongos Secos Boletus 100g", "categoria": "Especias y Semillas", "precio": 5300, "stock": 0}, {"id": "PR105", "nombre": "Tomates Secos 100g", "categoria": "Especias y Semillas", "precio": 3900, "stock": 0}, {"id": "PR106", "nombre": "Hongos Secos Boletus 50g", "categoria": "Especias y Semillas", "precio": 2800, "stock": 0}, {"id": "PR107", "nombre": "Tomates Secos 50g", "categoria": "Especias y Semillas", "precio": 2000, "stock": 0}, {"id": "PR108", "nombre": "Pimentón Ahumado GOAT 100g", "categoria": "Especias y Semillas", "precio": 1200, "stock": 0}, {"id": "PR109", "nombre": "Ajo Granulado Blanco 100g", "categoria": "Especias y Semillas", "precio": 1800, "stock": 0}, {"id": "PR110", "nombre": "Canela en Rama 30g", "categoria": "Especias y Semillas", "precio": 1600, "stock": 0}, {"id": "PR111", "nombre": "Semilla de girasol tostada salada 100g", "categoria": "Especias y Semillas", "precio": 1300, "stock": 0}, {"id": "PR112", "nombre": "Curry Suave Ahumado 100g", "categoria": "Especias y Semillas", "precio": 1200, "stock": 0}];

const RECETAS_INICIALES = [{"idProducto": "PR001", "idInsumo": "INS001", "cantidad": 0.3}, {"idProducto": "PR001", "idInsumo": "INS003", "cantidad": 0.1}, {"idProducto": "PR001", "idInsumo": "INS004", "cantidad": 0.3}, {"idProducto": "PR001", "idInsumo": "INS005", "cantidad": 0.1}, {"idProducto": "PR001", "idInsumo": "INS016", "cantidad": 0.1}, {"idProducto": "PR001", "idInsumo": "INS017", "cantidad": 0.1}, {"idProducto": "PR001", "idInsumo": "INS035", "cantidad": 1.0}, {"idProducto": "PR001", "idInsumo": "INS037", "cantidad": 1.0}, {"idProducto": "PR002", "idInsumo": "INS001", "cantidad": 0.15}, {"idProducto": "PR002", "idInsumo": "INS003", "cantidad": 0.05}, {"idProducto": "PR002", "idInsumo": "INS004", "cantidad": 0.15}, {"idProducto": "PR002", "idInsumo": "INS005", "cantidad": 0.05}, {"idProducto": "PR002", "idInsumo": "INS016", "cantidad": 0.05}, {"idProducto": "PR002", "idInsumo": "INS017", "cantidad": 0.05}, {"idProducto": "PR002", "idInsumo": "INS035", "cantidad": 1.0}, {"idProducto": "PR002", "idInsumo": "INS038", "cantidad": 1.0}];

const STORAGE_KEY = "goat-datos-v1"; // fallback local si Supabase no está configurado
const ROW_ID = "goat"; // fila única compartida en la tabla app_data
const fmt = (n) => new Intl.NumberFormat("es-AR", { style: "currency", currency: "ARS", maximumFractionDigits: 0 }).format(Math.round(n || 0));
const fmtNum = (n, d = 2) => new Intl.NumberFormat("es-AR", { maximumFractionDigits: d }).format(n || 0);
const uid = (p) => p + Math.random().toString(36).slice(2, 8).toUpperCase();
const todayISO = () => new Date().toISOString().slice(0, 10);

// Agrupamiento de fechas por día / semana (arranca el lunes) / mes, para reportes.
function claveDelPeriodo(fechaStr, granularidad) {
  if (granularidad === "mes") return fechaStr.slice(0, 7); // YYYY-MM
  if (granularidad === "dia") return fechaStr;
  const d = new Date(fechaStr + "T00:00:00");
  const diaSemana = d.getDay(); // 0 = domingo
  const offsetALunes = diaSemana === 0 ? -6 : 1 - diaSemana;
  d.setDate(d.getDate() + offsetALunes);
  return d.toISOString().slice(0, 10);
}
const MESES_CORTOS = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"];
function etiquetaPeriodo(clave, granularidad) {
  const [y, m, d] = clave.split("-");
  if (granularidad === "mes") return `${MESES_CORTOS[parseInt(m, 10) - 1]} ${y}`;
  if (granularidad === "semana") return `Semana del ${d}/${m}/${y}`;
  return `${d}/${m}/${y}`;
}

// Exporta una o varias listas a un archivo .xlsx.
// sheets: { "Nombre de hoja": [ {col1: valor, col2: valor}, ... ], ... }
function exportarExcel(nombreArchivo, sheets) {
  const wb = XLSX.utils.book_new();
  Object.entries(sheets).forEach(([nombreHoja, filas]) => {
    const ws = XLSX.utils.json_to_sheet(filas);
    XLSX.utils.book_append_sheet(wb, ws, nombreHoja.slice(0, 31)); // Excel limita el nombre de hoja a 31 caracteres
  });
  XLSX.writeFile(wb, `${nombreArchivo}-${todayISO()}.xlsx`);
}

function BotonExportar({ onClick, label = "Exportar" }) {
  return (
    <button
      onClick={onClick}
      className="flex items-center gap-2 border border-stone-300 hover:bg-stone-100 text-stone-700 px-3 py-2 rounded-lg text-sm font-medium"
    >
      <Icon name="download" className="w-4 h-4" /> {label}
    </button>
  );
}

// Tamaño físico de la etiqueta Niimbot B1 del usuario: 50 x 80 mm.
// A ~203dpi (resolución típica de estas impresoras térmicas), 1mm ≈ 8px.
const ETIQUETA_MM = { ancho: 50, alto: 80 };
const ETIQUETA_PX_POR_MM = 8;

// Genera una imagen PNG con el resumen de un cliente (todos sus pedidos + total),
// del tamaño exacto de la etiqueta, y dispara la descarga. Esa imagen se importa
// después en la app Niimbot para imprimirla por Bluetooth (un navegador no puede
// mandarle la impresión directamente a la Niimbot).
async function generarEtiquetaCliente(grupo, productos) {
  const filas = grupo.items.map((p) => {
    const precio = productos.find((prod) => prod.id === p.idProducto)?.precio || 0;
    return { ...p, precioUnitario: precio, subtotal: precio * p.cantidad };
  });
  const total = filas.reduce((s, f) => s + f.subtotal, 0);
  const fechaHoy = new Date().toLocaleDateString("es-AR");

  const w = ETIQUETA_MM.ancho * ETIQUETA_PX_POR_MM;
  const h = ETIQUETA_MM.alto * ETIQUETA_PX_POR_MM;
  const margen = 16;
  const anchoUtil = w - margen * 2;

  const canvas = document.createElement("canvas");
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext("2d");
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, w, h);
  ctx.fillStyle = "#000000";
  ctx.textBaseline = "top";

  let y = margen;

  // Logo (si no carga por algún motivo, seguimos sin él)
  const logo = await new Promise((resolve) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => resolve(null);
    img.src = "/logo.png";
  });
  if (logo) {
    const logoW = Math.min(110, anchoUtil);
    const logoH = (logo.height / logo.width) * logoW;
    ctx.drawImage(logo, (w - logoW) / 2, y, logoW, logoH);
    y += logoH + 8;
  }

  ctx.textAlign = "center";
  ctx.font = "bold 18px sans-serif";
  ctx.fillText(grupo.cliente, w / 2, y);
  y += 24;

  ctx.font = "13px sans-serif";
  ctx.fillStyle = "#555555";
  ctx.fillText(fechaHoy, w / 2, y);
  ctx.fillStyle = "#000000";
  y += 22;

  ctx.strokeStyle = "#000000";
  ctx.beginPath();
  ctx.moveTo(margen, y);
  ctx.lineTo(w - margen, y);
  ctx.stroke();
  y += 12;

  ctx.textAlign = "left";

  function ajustarTexto(texto, maxWidth, font) {
    ctx.font = font;
    const palabras = texto.split(" ");
    const lineas = [];
    let actual = "";
    palabras.forEach((palabra) => {
      const prueba = actual ? actual + " " + palabra : palabra;
      if (ctx.measureText(prueba).width > maxWidth && actual) {
        lineas.push(actual);
        actual = palabra;
      } else {
        actual = prueba;
      }
    });
    if (actual) lineas.push(actual);
    return lineas;
  }

  filas.forEach((f) => {
    const fontProducto = "13px sans-serif";
    const lineas = ajustarTexto(`${f.cantidad}x ${f.nombreProducto}`, anchoUtil, fontProducto);
    ctx.font = fontProducto;
    lineas.forEach((linea) => {
      ctx.fillText(linea, margen, y);
      y += 16;
    });
    ctx.font = "12px sans-serif";
    ctx.fillStyle = "#444444";
    ctx.textAlign = "right";
    ctx.fillText(fmt(f.subtotal), w - margen, y);
    ctx.textAlign = "left";
    ctx.fillStyle = "#000000";
    y += 20;
  });

  y += 4;
  ctx.beginPath();
  ctx.moveTo(margen, y);
  ctx.lineTo(w - margen, y);
  ctx.stroke();
  y += 14;

  ctx.textAlign = "right";
  ctx.font = "bold 20px sans-serif";
  ctx.fillText(`Total: ${fmt(total)}`, w - margen, y);

  const dataUrl = canvas.toDataURL("image/png");
  const a = document.createElement("a");
  a.href = dataUrl;
  a.download = `etiqueta-${grupo.cliente.replace(/\s+/g, "_")}-${todayISO()}.png`;
  a.click();
}

/* ============ ICONOS (línea simple) ============ */
const Icon = ({ name, className = "w-5 h-5" }) => {
  const paths = {
    dashboard: "M3 3h8v8H3V3zm10 0h8v5h-8V3zM3 13h8v8H3v-8zm10 3h8v5h-8v-5z",
    insumos: "M12 2c-3 3-5 6-5 9a5 5 0 0010 0c0-3-2-6-5-9zM7 21h10",
    productos: "M20 7l-8-4-8 4v10l8 4 8-4V7zM4 7l8 4 8-4M12 11v10",
    recetas: "M4 3h16v18l-8-4-8 4V3z M8 8h8M8 12h5",
    ventas: "M3 3v18h18M7 15l4-4 3 3 5-6",
    pedidos: "M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2M9 12l2 2 4-4",
    listaPrecios: "M4 4h11l5 8-5 8H4V4zM9 12h.01",
    pvp: "M12 2v20M17 5H9.5a3.5 3.5 0 000 7h5a3.5 3.5 0 010 7H6",
    plus: "M12 5v14M5 12h14",
    trash: "M4 7h16M9 7V4h6v3M6 7l1 14h10l1-14",
    edit: "M12 20h9M16.5 3.5a2.1 2.1 0 013 3L7 19l-4 1 1-4L16.5 3.5z",
    warn: "M12 2L2 21h20L12 2zm0 6v6m0 3h.01",
    check: "M20 6L9 17l-5-5",
    save: "M19 21H5a2 2 0 01-2-2V5a2 2 0 012-2h11l5 5v11a2 2 0 01-2 2zM7 3v6h8V3M7 21v-8h10v8",
    download: "M12 3v12m0 0l-4-4m4 4l4-4M4 21h16",
  };
  return (
    <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.8" strokeLinecap="round" strokeLinejoin="round" className={className}>
      <path d={paths[name] || ""} />
    </svg>
  );
};

/* ============ BARRA DE NIVEL "FRASCO" (elemento distintivo) ============ */
const JarLevel = ({ actual, minimo }) => {
  const max = Math.max(actual, minimo * 2, 1);
  const pct = Math.min(100, (actual / max) * 100);
  const low = actual <= minimo;
  return (
    <div className="flex items-center gap-2 w-full">
      <div className="relative h-4 flex-1 rounded-full bg-stone-100 border border-stone-200 overflow-hidden">
        <div
          className={`absolute inset-y-0 left-0 rounded-full transition-all ${low ? "bg-orange-500" : "bg-amber-700"}`}
          style={{ width: pct + "%" }}
        />
        {minimo > 0 && (
          <div className="absolute inset-y-0 border-l-2 border-dashed border-stone-500/50" style={{ left: Math.min(100, (minimo / max) * 100) + "%" }} />
        )}
      </div>
      {low && <Icon name="warn" className="w-4 h-4 text-orange-600 shrink-0" />}
    </div>
  );
};

/* ============ APP ============ */
export default function GoatApp() {
  const [tab, setTab] = useState("dashboard");
  const [insumos, setInsumos] = useState(INSUMOS_INICIALES);
  const [productos, setProductos] = useState(PRODUCTOS_INICIALES);
  const [recetas, setRecetas] = useState(RECETAS_INICIALES);
  const [ventas, setVentas] = useState([]);
  const [pedidos, setPedidos] = useState([]);
  const [loaded, setLoaded] = useState(false);
  const [saveState, setSaveState] = useState("idle"); // idle | saving | saved
  const [syncStatus, setSyncStatus] = useState(supabaseConfigured ? "checking" : "local"); // checking | synced | error | local
  const [syncError, setSyncError] = useState("");
  const lastLocalWrite = useRef(0); // timestamp del último guardado propio, para no reprocesar el eco de Supabase

  // Cargar datos: desde Supabase si está configurado, si no desde localStorage (modo solo-este-navegador)
  useEffect(() => {
    (async () => {
      if (supabaseConfigured) {
        try {
          const { data, error } = await supabase.from("app_data").select("data").eq("id", ROW_ID).maybeSingle();
          if (error) throw error;
          if (data && data.data) {
            const d = data.data;
            if (d.insumos) setInsumos(d.insumos);
            if (d.productos) setProductos(d.productos);
            if (d.recetas) setRecetas(d.recetas);
            if (d.ventas) setVentas(d.ventas);
            if (d.pedidos) setPedidos(d.pedidos);
          } else {
            // primera vez: no existe la fila todavía, la creamos con los datos iniciales
            const { error: upsertError } = await supabase.from("app_data").upsert({ id: ROW_ID, data: { insumos, productos, recetas, ventas, pedidos } });
            if (upsertError) throw upsertError;
          }
          setSyncStatus("synced");
        } catch (e) {
          console.error("Error cargando desde Supabase, uso respaldo local:", e);
          setSyncStatus("error");
          setSyncError(e.message || "No se pudo conectar a Supabase");
          try {
            const raw = localStorage.getItem(STORAGE_KEY);
            if (raw) {
              const d = JSON.parse(raw);
              if (d.insumos) setInsumos(d.insumos);
              if (d.productos) setProductos(d.productos);
              if (d.recetas) setRecetas(d.recetas);
              if (d.ventas) setVentas(d.ventas);
              if (d.pedidos) setPedidos(d.pedidos);
            }
          } catch (e2) {}
        }
      } else {
        try {
          const raw = localStorage.getItem(STORAGE_KEY);
          if (raw) {
            const d = JSON.parse(raw);
            if (d.insumos) setInsumos(d.insumos);
            if (d.productos) setProductos(d.productos);
            if (d.recetas) setRecetas(d.recetas);
            if (d.ventas) setVentas(d.ventas);
            if (d.pedidos) setPedidos(d.pedidos);
          }
        } catch (e) {}
      }
      setLoaded(true);
    })();
  }, []);

  // Escuchar cambios hechos desde OTRAS pestañas/dispositivos y traerlos en vivo
  useEffect(() => {
    if (!supabaseConfigured) return;
    const channel = supabase
      .channel("app_data_changes")
      .on("postgres_changes", { event: "UPDATE", schema: "public", table: "app_data", filter: `id=eq.${ROW_ID}` }, (payload) => {
        // Si el cambio lo disparamos nosotros mismos hace menos de 2s, lo ignoramos (evita eco)
        if (Date.now() - lastLocalWrite.current < 2000) return;
        const d = payload.new?.data;
        if (!d) return;
        if (d.insumos) setInsumos(d.insumos);
        if (d.productos) setProductos(d.productos);
        if (d.recetas) setRecetas(d.recetas);
        if (d.ventas) setVentas(d.ventas);
        if (d.pedidos) setPedidos(d.pedidos);
      })
      .subscribe((status) => {
        // "CHANNEL_ERROR" o "TIMED_OUT" indican que Realtime no está habilitado o hay un problema de conexión
        if (status === "CHANNEL_ERROR" || status === "TIMED_OUT") {
          setSyncStatus("error");
          setSyncError("No se pudo conectar el canal en vivo (revisá que habilitaste Realtime para la tabla app_data)");
        }
      });
    return () => supabase.removeChannel(channel);
  }, []);

  // Guardar (con debounce simple): a Supabase si está configurado, si no a localStorage
  useEffect(() => {
    if (!loaded) return;
    setSaveState("saving");
    const t = setTimeout(async () => {
      const payload = { insumos, productos, recetas, ventas, pedidos };
      if (supabaseConfigured) {
        try {
          lastLocalWrite.current = Date.now();
          const { error } = await supabase.from("app_data").upsert({ id: ROW_ID, data: payload, updated_at: new Date().toISOString() });
          if (error) throw error;
          setSaveState("saved");
          setSyncStatus("synced");
          setSyncError("");
        } catch (e) {
          console.error("Error guardando en Supabase:", e);
          setSaveState("idle");
          setSyncStatus("error");
          setSyncError(e.message || "No se pudo guardar en Supabase");
        }
      } else {
        try {
          localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
          setSaveState("saved");
        } catch (e) {
          setSaveState("idle");
        }
      }
    }, 500);
    return () => clearTimeout(t);
  }, [insumos, productos, recetas, ventas, pedidos, loaded]);

  const insumoMap = useMemo(() => Object.fromEntries(insumos.map((i) => [i.id, i])), [insumos]);
  const productoMap = useMemo(() => Object.fromEntries(productos.map((p) => [p.id, p])), [productos]);

  const costoProducto = useCallback(
    (idProducto) => {
      const items = recetas.filter((r) => r.idProducto === idProducto);
      return items.reduce((sum, r) => sum + (insumoMap[r.idInsumo]?.costo || 0) * (r.cantidad || 0), 0);
    },
    [recetas, insumoMap]
  );

  const insumosBajoStock = insumos.filter((i) => i.stockActual <= i.stockMinimo && i.stockMinimo > 0);
  const productosBajoStock = productos.filter((p) => p.stock <= 0);
  const valorInventarioInsumos = insumos.reduce((s, i) => s + i.costo * i.stockActual, 0);
  const valorInventarioProductos = productos.reduce((s, p) => s + p.precio * p.stock, 0);
  const totalVentasIngresos = ventas.reduce((s, v) => s + v.total, 0);
  const totalVentasGanancia = ventas.reduce((s, v) => s + (v.ganancia || 0), 0);

  const NAV = [
    { id: "dashboard", label: "Panel", icon: "dashboard" },
    { id: "insumos", label: "Insumos", icon: "insumos" },
    { id: "productos", label: "Productos", icon: "productos" },
    { id: "recetas", label: "Recetas", icon: "recetas" },
    { id: "pedidos", label: "Pedidos", icon: "pedidos" },
    { id: "ventas", label: "Ventas", icon: "ventas" },
    { id: "pvp", label: "Calculadora PVP", icon: "pvp" },
    { id: "precios", label: "Lista de Precios", icon: "listaPrecios" },
  ];

  return (
    <div className="w-full min-h-screen bg-stone-50 text-stone-900" style={{ fontFamily: "'Public Sans', system-ui, sans-serif" }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Fraunces:opsz,wght@9..144,400;9..144,600;9..144,700&family=Public+Sans:wght@400;500;600;700&family=JetBrains+Mono:wght@400;500;700&display=swap');
        .font-display { font-family: 'Fraunces', serif; font-optical-sizing: auto; }
        .font-mono-num { font-family: 'JetBrains Mono', monospace; }
        ::-webkit-scrollbar { width: 8px; height: 8px; }
        ::-webkit-scrollbar-thumb { background: #d6d3d1; border-radius: 4px; }
        .no-scrollbar::-webkit-scrollbar { display: none; }
        .no-scrollbar { -ms-overflow-style: none; scrollbar-width: none; }
      `}</style>

      {/* BARRA SUPERIOR MÓVIL (reemplaza al sidebar en pantallas chicas) */}
      <div className="md:hidden sticky top-0 z-30 bg-stone-900 text-stone-100">
        <div className="flex items-center justify-between px-4 pt-4 pb-2">
          <div>
            <div className="font-display text-2xl tracking-tight text-amber-500 leading-none">GOAT</div>
            <div className="text-[10px] text-stone-400 mt-0.5 tracking-wide uppercase">Frutos Secos Premium</div>
          </div>
          <div className={`flex items-center gap-1.5 text-[11px] ${syncStatus === "error" ? "text-orange-400" : "text-stone-400"}`}>
            <Icon name={saveState === "saving" ? "save" : syncStatus === "error" ? "warn" : "check"} className="w-3.5 h-3.5 shrink-0" />
            {saveState === "saving" ? "Guardando…" : syncStatus === "synced" ? "Sincronizado" : syncStatus === "checking" ? "Conectando…" : syncStatus === "error" ? "Sin conexión" : "Solo local"}
          </div>
        </div>
        <nav className="flex gap-1.5 overflow-x-auto no-scrollbar px-3 pb-3">
          {NAV.map((n) => (
            <button
              key={n.id}
              onClick={() => setTab(n.id)}
              className={`shrink-0 flex items-center gap-1.5 px-3 py-2 rounded-lg text-xs font-medium whitespace-nowrap transition-colors ${
                tab === n.id ? "bg-amber-700 text-white" : "text-stone-300 bg-stone-800/60"
              }`}
            >
              <Icon name={n.icon} className="w-4 h-4" />
              {n.label}
            </button>
          ))}
        </nav>
      </div>

      <div className="flex flex-col md:flex-row">
        {/* SIDEBAR (solo escritorio) */}
        <aside className="hidden md:flex w-60 shrink-0 min-h-screen bg-stone-900 text-stone-100 flex-col">
          <div className="px-6 pt-8 pb-6 border-b border-stone-700/60">
            <div className="font-display text-3xl tracking-tight text-amber-500">GOAT</div>
            <div className="text-xs text-stone-400 mt-1 tracking-wide uppercase">Frutos Secos Premium</div>
          </div>
          <nav className="flex-1 px-3 py-4 space-y-1">
            {NAV.map((n) => (
              <button
                key={n.id}
                onClick={() => setTab(n.id)}
                className={`w-full flex items-center gap-3 px-3 py-2.5 rounded-lg text-sm font-medium transition-colors ${
                  tab === n.id ? "bg-amber-700 text-white" : "text-stone-300 hover:bg-stone-800"
                }`}
              >
                <Icon name={n.icon} className="w-4.5 h-4.5" />
                {n.label}
              </button>
            ))}
          </nav>
          <div className="px-6 py-4 border-t border-stone-700/60 text-xs">
            <div className={`flex items-center gap-2 ${syncStatus === "error" ? "text-orange-400" : "text-stone-500"}`}>
              <Icon name={saveState === "saving" ? "save" : syncStatus === "error" ? "warn" : "check"} className="w-3.5 h-3.5" />
              {saveState === "saving"
                ? "Guardando…"
                : syncStatus === "synced"
                ? "Sincronizado"
                : syncStatus === "checking"
                ? "Conectando…"
                : syncStatus === "error"
                ? "Sin conexión a la base"
                : "Guardado (solo este navegador)"}
            </div>
            {syncStatus === "error" && syncError && (
              <div className="mt-1 text-[10px] text-stone-500 leading-snug">{syncError}</div>
            )}
          </div>
        </aside>

        {/* MAIN */}
        <main className="flex-1 min-w-0 p-4 sm:p-6 md:p-8">
          {syncStatus === "error" && (
            <div className="mb-4 bg-orange-50 border border-orange-200 text-orange-800 text-sm rounded-xl px-4 py-3 flex items-start gap-2">
              <Icon name="warn" className="w-4 h-4 mt-0.5 shrink-0" />
              <div>
                <div className="font-medium">No se pudo conectar con Supabase. Los cambios se están guardando solo en este navegador.</div>
                <div className="text-xs mt-1 text-orange-700">{syncError}</div>
              </div>
            </div>
          )}
          {tab === "dashboard" && (
            <Dashboard
              insumos={insumos}
              productos={productos}
              recetas={recetas}
              costoProducto={costoProducto}
              insumosBajoStock={insumosBajoStock}
              productosBajoStock={productosBajoStock}
              valorInventarioInsumos={valorInventarioInsumos}
              valorInventarioProductos={valorInventarioProductos}
              totalVentasIngresos={totalVentasIngresos}
              totalVentasGanancia={totalVentasGanancia}
              ventas={ventas}
              pedidos={pedidos}
              setTab={setTab}
            />
          )}
          {tab === "insumos" && <Insumos insumos={insumos} setInsumos={setInsumos} />}
          {tab === "productos" && (
            <Productos productos={productos} setProductos={setProductos} costoProducto={costoProducto} recetas={recetas} />
          )}
          {tab === "recetas" && (
            <Recetas productos={productos} insumos={insumos} recetas={recetas} setRecetas={setRecetas} costoProducto={costoProducto} />
          )}
          {tab === "pedidos" && (
            <Pedidos
              productos={productos}
              setProductos={setProductos}
              insumos={insumos}
              setInsumos={setInsumos}
              recetas={recetas}
              pedidos={pedidos}
              setPedidos={setPedidos}
              setVentas={setVentas}
              costoProducto={costoProducto}
            />
          )}
          {tab === "ventas" && <Ventas ventas={ventas} />}
          {tab === "pvp" && <CalculadoraPVP productos={productos} recetas={recetas} costoProducto={costoProducto} />}
          {tab === "precios" && <ListaPrecios productos={productos} setProductos={setProductos} />}
        </main>
      </div>
    </div>
  );
}

/* ============ COMPONENTES: PANEL ============ */
function KpiCard({ label, value, sub, accent = "amber" }) {
  const accents = { amber: "text-amber-700", orange: "text-orange-600", emerald: "text-emerald-700", stone: "text-stone-700" };
  return (
    <div className="bg-white rounded-2xl border border-stone-200 p-5 shadow-sm">
      <div className="text-xs uppercase tracking-wide text-stone-500 font-medium">{label}</div>
      <div className={`font-mono-num text-2xl font-semibold mt-2 ${accents[accent]}`}>{value}</div>
      {sub && <div className="text-xs text-stone-400 mt-1">{sub}</div>}
    </div>
  );
}

function Dashboard({ insumos, productos, recetas, costoProducto, insumosBajoStock, productosBajoStock, valorInventarioInsumos, valorInventarioProductos, totalVentasIngresos, totalVentasGanancia, ventas, pedidos, setTab }) {
  const pendientes = pedidos.filter((p) => p.estado === "Pendiente");

  const exportarTodo = () => {
    exportarExcel("goat-datos-completos", {
      Insumos: insumos.map((i) => ({
        ID: i.id,
        Nombre: i.nombre,
        "Costo (kg o un.)": i.costo,
        "Stock actual": i.stockActual,
        "Stock mínimo": i.stockMinimo,
      })),
      Productos: productos.map((p) => {
        const tieneReceta = recetas.some((r) => r.idProducto === p.id);
        const costo = tieneReceta ? costoProducto(p.id) : null;
        const margen = costo != null && p.precio > 0 ? ((p.precio - costo) / p.precio) * 100 : null;
        return {
          ID: p.id,
          Nombre: p.nombre,
          "Costo (receta)": costo != null ? Number(costo.toFixed(2)) : "",
          "Precio de venta": p.precio,
          "Margen %": margen != null ? Number(margen.toFixed(1)) : "",
          Stock: p.stock,
        };
      }),
      Recetas: recetas.map((r) => {
        const prod = productos.find((p) => p.id === r.idProducto);
        const ins = insumos.find((i) => i.id === r.idInsumo);
        return {
          "ID Producto": r.idProducto,
          Producto: prod?.nombre || "",
          "ID Insumo": r.idInsumo,
          Insumo: ins?.nombre || "",
          Cantidad: r.cantidad,
          "Subtotal costo": Number(((ins?.costo || 0) * r.cantidad).toFixed(2)),
        };
      }),
      Pedidos: pedidos.map((p) => ({
        Fecha: p.fecha,
        Producto: p.nombreProducto,
        Cliente: p.cliente,
        "Medio de pago": p.medioPago,
        Cantidad: p.cantidad,
        Estado: p.estado,
        "Fecha entrega": p.fechaEntrega || "",
      })),
      Ventas: ventas.map((v) => ({
        Fecha: v.fecha,
        Producto: v.nombreProducto,
        Cliente: v.cliente,
        "Medio de pago": v.medioPago,
        Cantidad: v.cantidad,
        Total: v.total,
        Ganancia: Number((v.ganancia || 0).toFixed(2)),
      })),
    });
  };

  return (
    <div>
      <header className="mb-6 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="font-display text-3xl font-semibold text-stone-900">Panel general</h1>
          <p className="text-stone-500 mt-1">Foto actual del negocio: stock, costos y ventas registradas.</p>
        </div>
        <BotonExportar label="Exportar todo" onClick={exportarTodo} />
      </header>

      <div className="grid grid-cols-2 md:grid-cols-5 gap-4 mb-8">
        <KpiCard label="Valor insumos en stock" value={fmt(valorInventarioInsumos)} sub={`${insumos.length} insumos cargados`} />
        <KpiCard label="Valor productos en stock" value={fmt(valorInventarioProductos)} sub={`${productos.length} productos cargados`} />
        <button onClick={() => setTab && setTab("pedidos")} className="text-left">
          <KpiCard label="Pedidos pendientes" value={pendientes.length} sub="Esperando confirmación de entrega" accent={pendientes.length > 0 ? "orange" : "stone"} />
        </button>
        <KpiCard label="Ingresos por ventas" value={fmt(totalVentasIngresos)} sub={`${ventas.length} ventas registradas`} accent="emerald" />
        <KpiCard label="Ganancia acumulada" value={fmt(totalVentasGanancia)} sub="Ingresos − costo de insumos" accent="emerald" />
      </div>

      <div className="grid md:grid-cols-2 gap-6">
        <div className="bg-white rounded-2xl border border-stone-200 p-5">
          <h2 className="font-semibold text-stone-800 flex items-center gap-2 mb-3">
            <Icon name="warn" className="w-4 h-4 text-orange-600" /> Insumos bajo stock mínimo
          </h2>
          {insumosBajoStock.length === 0 ? (
            <p className="text-sm text-stone-400">Ningún insumo por debajo del mínimo (o no configuraste mínimos todavía).</p>
          ) : (
            <ul className="divide-y divide-stone-100">
              {insumosBajoStock.map((i) => (
                <li key={i.id} className="py-2 flex justify-between text-sm">
                  <span>{i.nombre}</span>
                  <span className="font-mono-num text-orange-600">{fmtNum(i.stockActual)} / mín {fmtNum(i.stockMinimo)}</span>
                </li>
              ))}
            </ul>
          )}
        </div>
        <div className="bg-white rounded-2xl border border-stone-200 p-5">
          <h2 className="font-semibold text-stone-800 flex items-center gap-2 mb-3">
            <Icon name="warn" className="w-4 h-4 text-orange-600" /> Productos sin stock
          </h2>
          {productosBajoStock.length === 0 ? (
            <p className="text-sm text-stone-400">Todos los productos tienen stock cargado.</p>
          ) : (
            <ul className="divide-y divide-stone-100 max-h-56 overflow-y-auto">
              {productosBajoStock.slice(0, 20).map((p) => (
                <li key={p.id} className="py-2 flex justify-between text-sm">
                  <span>{p.nombre}</span>
                  <span className="font-mono-num text-orange-600">{p.stock} un.</span>
                </li>
              ))}
              {productosBajoStock.length > 20 && (
                <li className="py-2 text-xs text-stone-400">…y {productosBajoStock.length - 20} más</li>
              )}
            </ul>
          )}
        </div>
      </div>
    </div>
  );
}

/* ============ COMPONENTES: INSUMOS ============ */
function Insumos({ insumos, setInsumos }) {
  const [q, setQ] = useState("");
  const [editing, setEditing] = useState(null); // id en edición
  const [draft, setDraft] = useState({});
  const [adding, setAdding] = useState(false);
  const [newItem, setNewItem] = useState({ id: "", nombre: "", costo: 0, stockActual: 0, stockMinimo: 0 });

  const filtered = insumos.filter((i) => i.nombre.toLowerCase().includes(q.toLowerCase()) || i.id.toLowerCase().includes(q.toLowerCase()));

  const startEdit = (i) => { setEditing(i.id); setDraft(i); };
  const saveEdit = () => { setInsumos((prev) => prev.map((i) => (i.id === editing ? { ...draft, costo: Number(draft.costo), stockActual: Number(draft.stockActual), stockMinimo: Number(draft.stockMinimo) } : i))); setEditing(null); };
  const remove = (id) => { if (confirm("¿Eliminar este insumo?")) setInsumos((prev) => prev.filter((i) => i.id !== id)); };
  const addNew = () => {
    if (!newItem.nombre.trim()) return;
    const id = newItem.id.trim() || uid("INS");
    setInsumos((prev) => [...prev, { ...newItem, id, costo: Number(newItem.costo), stockActual: Number(newItem.stockActual), stockMinimo: Number(newItem.stockMinimo) }]);
    setNewItem({ id: "", nombre: "", costo: 0, stockActual: 0, stockMinimo: 0 });
    setAdding(false);
  };

  return (
    <div>
      <header className="mb-6 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="font-display text-3xl font-semibold text-stone-900">Insumos</h1>
          <p className="text-stone-500 mt-1">Materia prima: frutos secos, deshidratados, envases y etiquetas.</p>
        </div>
        <div className="flex gap-2">
          <BotonExportar
            onClick={() =>
              exportarExcel("goat-insumos", {
                Insumos: insumos.map((i) => ({
                  ID: i.id,
                  Nombre: i.nombre,
                  "Costo (kg o un.)": i.costo,
                  "Stock actual": i.stockActual,
                  "Stock mínimo": i.stockMinimo,
                })),
              })
            }
          />
          <button onClick={() => setAdding(true)} className="flex items-center gap-2 bg-amber-700 hover:bg-amber-800 text-white px-4 py-2 rounded-lg text-sm font-medium">
            <Icon name="plus" className="w-4 h-4" /> Nuevo insumo
          </button>
        </div>
      </header>

      <input
        value={q}
        onChange={(e) => setQ(e.target.value)}
        placeholder="Buscar insumo por nombre o ID…"
        className="w-full max-w-md mb-4 px-4 py-2 rounded-lg border border-stone-300 text-sm focus:outline-none focus:ring-2 focus:ring-amber-600"
      />

      {adding && (
        <div className="bg-white border border-amber-300 rounded-xl p-4 mb-4 grid grid-cols-1 sm:grid-cols-2 md:grid-cols-5 gap-3 items-end">
          <Field label="ID (opcional)"><input value={newItem.id} onChange={(e) => setNewItem({ ...newItem, id: e.target.value })} className="input" /></Field>
          <Field label="Nombre"><input value={newItem.nombre} onChange={(e) => setNewItem({ ...newItem, nombre: e.target.value })} className="input" /></Field>
          <Field label="Costo / kg o un."><input type="number" value={newItem.costo} onChange={(e) => setNewItem({ ...newItem, costo: e.target.value })} className="input" /></Field>
          <Field label="Stock actual"><input type="number" value={newItem.stockActual} onChange={(e) => setNewItem({ ...newItem, stockActual: e.target.value })} className="input" /></Field>
          <Field label="Stock mínimo"><input type="number" value={newItem.stockMinimo} onChange={(e) => setNewItem({ ...newItem, stockMinimo: e.target.value })} className="input" /></Field>
          <div className="col-span-2 md:col-span-5 flex gap-2 justify-end">
            <button onClick={() => setAdding(false)} className="px-3 py-1.5 text-sm rounded-lg text-stone-500 hover:bg-stone-100">Cancelar</button>
            <button onClick={addNew} className="px-3 py-1.5 text-sm rounded-lg bg-amber-700 text-white">Guardar</button>
          </div>
        </div>
      )}

      <div className="bg-white rounded-2xl border border-stone-200 overflow-hidden overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-stone-100 text-stone-600 text-xs uppercase tracking-wide">
            <tr>
              <th className="text-left px-4 py-3">Insumo</th>
              <th className="text-right px-4 py-3">Costo</th>
              <th className="text-left px-4 py-3 w-64">Stock (actual / mínimo)</th>
              <th className="px-4 py-3 w-24"></th>
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {filtered.map((i) =>
              editing === i.id ? (
                <tr key={i.id} className="bg-amber-50">
                  <td className="px-4 py-2"><input value={draft.nombre} onChange={(e) => setDraft({ ...draft, nombre: e.target.value })} className="input" /></td>
                  <td className="px-4 py-2"><input type="number" value={draft.costo} onChange={(e) => setDraft({ ...draft, costo: e.target.value })} className="input text-right" /></td>
                  <td className="px-4 py-2">
                    <div className="flex gap-2">
                      <input type="number" value={draft.stockActual} onChange={(e) => setDraft({ ...draft, stockActual: e.target.value })} className="input w-20" />
                      <input type="number" value={draft.stockMinimo} onChange={(e) => setDraft({ ...draft, stockMinimo: e.target.value })} className="input w-20" />
                    </div>
                  </td>
                  <td className="px-4 py-2 text-right">
                    <button onClick={saveEdit} className="text-emerald-700 mr-2"><Icon name="check" className="w-4 h-4" /></button>
                  </td>
                </tr>
              ) : (
                <tr key={i.id} className="hover:bg-stone-50">
                  <td className="px-4 py-3">
                    <div className="font-medium text-stone-800">{i.nombre}</div>
                    <div className="text-xs text-stone-400 font-mono-num">{i.id}</div>
                  </td>
                  <td className="px-4 py-3 text-right font-mono-num">{fmt(i.costo)}</td>
                  <td className="px-4 py-3">
                    <JarLevel actual={i.stockActual} minimo={i.stockMinimo} />
                    <div className="text-xs text-stone-400 mt-1 font-mono-num">{fmtNum(i.stockActual)} / mín {fmtNum(i.stockMinimo)}</div>
                  </td>
                  <td className="px-4 py-3 text-right whitespace-nowrap">
                    <button onClick={() => startEdit(i)} className="text-stone-500 hover:text-amber-700 mr-3"><Icon name="edit" className="w-4 h-4" /></button>
                    <button onClick={() => remove(i.id)} className="text-stone-500 hover:text-red-600"><Icon name="trash" className="w-4 h-4" /></button>
                  </td>
                </tr>
              )
            )}
          </tbody>
        </table>
      </div>
      <StyleHelper />
    </div>
  );
}

/* ============ COMPONENTES: PRODUCTOS ============ */
function Productos({ productos, setProductos, costoProducto, recetas }) {
  const [q, setQ] = useState("");
  const [editing, setEditing] = useState(null);
  const [draft, setDraft] = useState({});
  const [adding, setAdding] = useState(false);
  const [newItem, setNewItem] = useState({ id: "", nombre: "", categoria: "", precio: 0, stock: 0 });

  const categorias = useMemo(() => [...new Set(productos.map((p) => p.categoria).filter(Boolean))].sort(), [productos]);
  const filtered = productos.filter((p) => p.nombre.toLowerCase().includes(q.toLowerCase()) || p.id.toLowerCase().includes(q.toLowerCase()));
  const tieneReceta = (id) => recetas.some((r) => r.idProducto === id);

  const startEdit = (p) => { setEditing(p.id); setDraft(p); };
  const saveEdit = () => { setProductos((prev) => prev.map((p) => (p.id === editing ? { ...draft, precio: Number(draft.precio), stock: Number(draft.stock) } : p))); setEditing(null); };
  const remove = (id) => { if (confirm("¿Eliminar este producto?")) setProductos((prev) => prev.filter((p) => p.id !== id)); };
  const addNew = () => {
    if (!newItem.nombre.trim()) return;
    const id = newItem.id.trim() || uid("PR");
    setProductos((prev) => [...prev, { ...newItem, id, precio: Number(newItem.precio), stock: Number(newItem.stock) }]);
    setNewItem({ id: "", nombre: "", categoria: "", precio: 0, stock: 0 });
    setAdding(false);
  };

  return (
    <div>
      <header className="mb-6 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="font-display text-3xl font-semibold text-stone-900">Productos terminados</h1>
          <p className="text-stone-500 mt-1">Mixes y productos listos para vender, con precio y stock de bolsas.</p>
        </div>
        <div className="flex gap-2">
          <BotonExportar
            onClick={() =>
              exportarExcel("goat-productos", {
                Productos: productos.map((p) => {
                  const costo = tieneReceta(p.id) ? costoProducto(p.id) : null;
                  const margen = costo != null && p.precio > 0 ? ((p.precio - costo) / p.precio) * 100 : null;
                  return {
                    ID: p.id,
                    Nombre: p.nombre,
                    Categoría: p.categoria || "",
                    "Costo (receta)": costo != null ? Number(costo.toFixed(2)) : "",
                    "Precio de venta": p.precio,
                    "Margen %": margen != null ? Number(margen.toFixed(1)) : "",
                    Stock: p.stock,
                  };
                }),
              })
            }
          />
          <button onClick={() => setAdding(true)} className="flex items-center gap-2 bg-amber-700 hover:bg-amber-800 text-white px-4 py-2 rounded-lg text-sm font-medium">
            <Icon name="plus" className="w-4 h-4" /> Nuevo producto
          </button>
        </div>
      </header>

      <input value={q} onChange={(e) => setQ(e.target.value)} placeholder="Buscar producto por nombre o ID…" className="w-full max-w-md mb-4 px-4 py-2 rounded-lg border border-stone-300 text-sm focus:outline-none focus:ring-2 focus:ring-amber-600" />

      {adding && (
        <div className="bg-white border border-amber-300 rounded-xl p-4 mb-4 grid grid-cols-1 sm:grid-cols-2 md:grid-cols-5 gap-3 items-end">
          <Field label="ID (opcional)"><input value={newItem.id} onChange={(e) => setNewItem({ ...newItem, id: e.target.value })} className="input" /></Field>
          <Field label="Nombre"><input value={newItem.nombre} onChange={(e) => setNewItem({ ...newItem, nombre: e.target.value })} className="input" /></Field>
          <Field label="Categoría">
            <input value={newItem.categoria} onChange={(e) => setNewItem({ ...newItem, categoria: e.target.value })} className="input" list="lista-categorias" placeholder="Ej: Mixes Especiales" />
          </Field>
          <Field label="Precio de venta"><input type="number" value={newItem.precio} onChange={(e) => setNewItem({ ...newItem, precio: e.target.value })} className="input" /></Field>
          <Field label="Stock (bolsas)"><input type="number" value={newItem.stock} onChange={(e) => setNewItem({ ...newItem, stock: e.target.value })} className="input" /></Field>
          <div className="col-span-2 md:col-span-5 flex gap-2 justify-end">
            <button onClick={() => setAdding(false)} className="px-3 py-1.5 text-sm rounded-lg text-stone-500 hover:bg-stone-100">Cancelar</button>
            <button onClick={addNew} className="px-3 py-1.5 text-sm rounded-lg bg-amber-700 text-white">Guardar</button>
          </div>
        </div>
      )}
      <datalist id="lista-categorias">
        {categorias.map((c) => <option key={c} value={c} />)}
      </datalist>

      <div className="bg-white rounded-2xl border border-stone-200 overflow-hidden overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-stone-100 text-stone-600 text-xs uppercase tracking-wide">
            <tr>
              <th className="text-left px-4 py-3">Producto</th>
              <th className="text-left px-4 py-3">Categoría</th>
              <th className="text-right px-4 py-3">Costo (receta)</th>
              <th className="text-right px-4 py-3">Precio venta</th>
              <th className="text-right px-4 py-3">Margen</th>
              <th className="text-right px-4 py-3">Stock</th>
              <th className="px-4 py-3 w-24"></th>
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {filtered.map((p) => {
              const costo = tieneReceta(p.id) ? costoProducto(p.id) : null;
              const margen = costo != null && p.precio > 0 ? ((p.precio - costo) / p.precio) * 100 : null;
              return editing === p.id ? (
                <tr key={p.id} className="bg-amber-50">
                  <td className="px-4 py-2"><input value={draft.nombre} onChange={(e) => setDraft({ ...draft, nombre: e.target.value })} className="input" /></td>
                  <td className="px-4 py-2"><input value={draft.categoria || ""} onChange={(e) => setDraft({ ...draft, categoria: e.target.value })} className="input" list="lista-categorias" /></td>
                  <td className="px-4 py-2 text-right text-stone-400">{costo != null ? fmt(costo) : "—"}</td>
                  <td className="px-4 py-2"><input type="number" value={draft.precio} onChange={(e) => setDraft({ ...draft, precio: e.target.value })} className="input text-right" /></td>
                  <td className="px-4 py-2 text-right text-stone-400">—</td>
                  <td className="px-4 py-2"><input type="number" value={draft.stock} onChange={(e) => setDraft({ ...draft, stock: e.target.value })} className="input text-right" /></td>
                  <td className="px-4 py-2 text-right"><button onClick={saveEdit} className="text-emerald-700"><Icon name="check" className="w-4 h-4" /></button></td>
                </tr>
              ) : (
                <tr key={p.id} className="hover:bg-stone-50">
                  <td className="px-4 py-3">
                    <div className="font-medium text-stone-800">{p.nombre}</div>
                    <div className="text-xs text-stone-400 font-mono-num">{p.id}</div>
                  </td>
                  <td className="px-4 py-3 text-stone-600">{p.categoria || <span className="text-stone-300">—</span>}</td>
                  <td className="px-4 py-3 text-right font-mono-num text-stone-500">{costo != null ? fmt(costo) : "—"}</td>
                  <td className="px-4 py-3 text-right font-mono-num">{fmt(p.precio)}</td>
                  <td className="px-4 py-3 text-right font-mono-num">
                    {margen != null ? <span className={margen < 15 ? "text-orange-600" : "text-emerald-700"}>{fmtNum(margen, 1)}%</span> : "—"}
                  </td>
                  <td className={`px-4 py-3 text-right font-mono-num ${p.stock <= 0 ? "text-orange-600" : ""}`}>{p.stock}</td>
                  <td className="px-4 py-3 text-right whitespace-nowrap">
                    <button onClick={() => startEdit(p)} className="text-stone-500 hover:text-amber-700 mr-3"><Icon name="edit" className="w-4 h-4" /></button>
                    <button onClick={() => remove(p.id)} className="text-stone-500 hover:text-red-600"><Icon name="trash" className="w-4 h-4" /></button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      <StyleHelper />
    </div>
  );
}

/* ============ COMPONENTES: RECETAS ============ */
function Recetas({ productos, insumos, recetas, setRecetas, costoProducto }) {
  const [idProducto, setIdProducto] = useState(productos[0]?.id || "");
  const [nuevoInsumo, setNuevoInsumo] = useState(insumos[0]?.id || "");
  const [cantidad, setCantidad] = useState(0.1);

  const itemsReceta = recetas.filter((r) => r.idProducto === idProducto);
  const producto = productos.find((p) => p.id === idProducto);
  const costo = costoProducto(idProducto);
  const margen = producto && producto.precio > 0 ? ((producto.precio - costo) / producto.precio) * 100 : null;

  const addLinea = () => {
    if (!idProducto || !nuevoInsumo) return;
    if (itemsReceta.some((r) => r.idInsumo === nuevoInsumo)) { alert("Ese insumo ya está en la receta."); return; }
    setRecetas((prev) => [...prev, { idProducto, idInsumo: nuevoInsumo, cantidad: Number(cantidad) }]);
  };
  const updateCantidad = (idInsumo, val) => {
    setRecetas((prev) => prev.map((r) => (r.idProducto === idProducto && r.idInsumo === idInsumo ? { ...r, cantidad: Number(val) } : r)));
  };
  const removeLinea = (idInsumo) => setRecetas((prev) => prev.filter((r) => !(r.idProducto === idProducto && r.idInsumo === idInsumo)));

  return (
    <div>
      <header className="mb-6 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="font-display text-3xl font-semibold text-stone-900">Recetas</h1>
          <p className="text-stone-500 mt-1">Definí qué insumos (y cuánta cantidad) lleva cada producto para calcular su costo real.</p>
        </div>
        <BotonExportar
          label="Exportar todas"
          onClick={() =>
            exportarExcel("goat-recetas", {
              Recetas: recetas.map((r) => {
                const prod = productos.find((p) => p.id === r.idProducto);
                const ins = insumos.find((i) => i.id === r.idInsumo);
                return {
                  "ID Producto": r.idProducto,
                  Producto: prod?.nombre || "",
                  "ID Insumo": r.idInsumo,
                  Insumo: ins?.nombre || "",
                  Cantidad: r.cantidad,
                  "Subtotal costo": Number(((ins?.costo || 0) * r.cantidad).toFixed(2)),
                };
              }),
            })
          }
        />
      </header>

      <div className="grid md:grid-cols-3 gap-6">
        <div className="md:col-span-1">
          <label className="text-xs uppercase tracking-wide text-stone-500 font-medium">Producto</label>
          <select value={idProducto} onChange={(e) => setIdProducto(e.target.value)} className="input mt-1 w-full">
            {productos.map((p) => (
              <option key={p.id} value={p.id}>{p.nombre}</option>
            ))}
          </select>

          <div className="mt-6 bg-white rounded-2xl border border-stone-200 p-4">
            <div className="text-xs uppercase text-stone-500 mb-2">Resumen</div>
            <div className="flex justify-between text-sm py-1"><span>Costo total receta</span><span className="font-mono-num">{fmt(costo)}</span></div>
            <div className="flex justify-between text-sm py-1"><span>Precio de venta</span><span className="font-mono-num">{fmt(producto?.precio || 0)}</span></div>
            <div className="flex justify-between text-sm py-1 border-t border-stone-100 mt-1 pt-2">
              <span>Margen</span>
              <span className={`font-mono-num font-semibold ${margen != null && margen < 15 ? "text-orange-600" : "text-emerald-700"}`}>
                {margen != null ? fmtNum(margen, 1) + "%" : "—"}
              </span>
            </div>
          </div>
        </div>

        <div className="md:col-span-2">
          <div className="bg-white rounded-2xl border border-stone-200 overflow-hidden overflow-x-auto">
            <table className="w-full text-sm">
              <thead className="bg-stone-100 text-stone-600 text-xs uppercase tracking-wide">
                <tr>
                  <th className="text-left px-4 py-3">Insumo</th>
                  <th className="text-right px-4 py-3 w-32">Cantidad</th>
                  <th className="text-right px-4 py-3 w-32">Subtotal</th>
                  <th className="px-4 py-3 w-16"></th>
                </tr>
              </thead>
              <tbody className="divide-y divide-stone-100">
                {itemsReceta.length === 0 && (
                  <tr><td colSpan={4} className="px-4 py-6 text-center text-stone-400">Sin insumos cargados para este producto todavía.</td></tr>
                )}
                {itemsReceta.map((r) => {
                  const ins = insumos.find((i) => i.id === r.idInsumo);
                  return (
                    <tr key={r.idInsumo}>
                      <td className="px-4 py-2">{ins?.nombre || r.idInsumo}</td>
                      <td className="px-4 py-2">
                        <input type="number" step="0.01" value={r.cantidad} onChange={(e) => updateCantidad(r.idInsumo, e.target.value)} className="input text-right" />
                      </td>
                      <td className="px-4 py-2 text-right font-mono-num">{fmt((ins?.costo || 0) * r.cantidad)}</td>
                      <td className="px-4 py-2 text-right"><button onClick={() => removeLinea(r.idInsumo)} className="text-stone-400 hover:text-red-600"><Icon name="trash" className="w-4 h-4" /></button></td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>

          <div className="mt-4 bg-white border border-stone-200 rounded-xl p-4 flex flex-wrap items-end gap-3">
            <div>
              <label className="text-xs uppercase tracking-wide text-stone-500">Agregar insumo</label>
              <select value={nuevoInsumo} onChange={(e) => setNuevoInsumo(e.target.value)} className="input mt-1">
                {insumos.map((i) => <option key={i.id} value={i.id}>{i.nombre}</option>)}
              </select>
            </div>
            <div>
              <label className="text-xs uppercase tracking-wide text-stone-500">Cantidad (kg/un.)</label>
              <input type="number" step="0.01" value={cantidad} onChange={(e) => setCantidad(e.target.value)} className="input mt-1 w-28" />
            </div>
            <button onClick={addLinea} className="flex items-center gap-2 bg-amber-700 hover:bg-amber-800 text-white px-4 py-2 rounded-lg text-sm font-medium">
              <Icon name="plus" className="w-4 h-4" /> Agregar
            </button>
          </div>
        </div>
      </div>
      <StyleHelper />
    </div>
  );
}

/* ============ COMPONENTES: VENTAS ============ */
/* ============ COMPONENTES: PEDIDOS ============ */
function Pedidos({ productos, setProductos, insumos, setInsumos, recetas, pedidos, setPedidos, setVentas, costoProducto }) {
  const [idProducto, setIdProducto] = useState(productos[0]?.id || "");
  const [cantidad, setCantidad] = useState(1);
  const [cliente, setCliente] = useState("");
  const [medioPago, setMedioPago] = useState("Efectivo");
  const [fecha, setFecha] = useState(todayISO());
  const [verEntregados, setVerEntregados] = useState(false);
  const [clienteAImprimir, setClienteAImprimir] = useState(null);
  const [clienteTicket58, setClienteTicket58] = useState(null);
  const [verListadoAgrupado, setVerListadoAgrupado] = useState(false);

  const producto =productos.find((p) => p.id === idProducto);
  const pendientes = pedidos.filter((p) => p.estado === "Pendiente");
  const entregados = pedidos.filter((p) => p.estado === "Entregado");

  // Agrupa los pedidos pendientes por cliente, para poder imprimir un comprobante consolidado
  const pendientesPorCliente = useMemo(() => {
    const grupos = {};
    pendientes.forEach((p) => {
      if (!grupos[p.cliente]) grupos[p.cliente] = [];
      grupos[p.cliente].push(p);
    });
    return Object.entries(grupos).map(([cliente, items]) => {
      const totalCliente = items.reduce((sum, p) => {
        const precio = productos.find((prod) => prod.id === p.idProducto)?.precio || 0;
        return sum + precio * p.cantidad;
      }, 0);
      return { cliente, items, totalCliente };
    });
  }, [pendientes, productos]);

  // Reporte por fecha: no afecta las listas operativas de arriba (esas siempre
  // muestran todo lo pendiente), es una vista aparte para consultar el histórico.
  const [desdeReporte, setDesdeReporte] = useState("");
  const [hastaReporte, setHastaReporte] = useState("");
  const [granularidadReporte, setGranularidadReporte] = useState("dia");

  const pedidosFiltradosReporte = useMemo(
    () => pedidos.filter((p) => (!desdeReporte || p.fecha >= desdeReporte) && (!hastaReporte || p.fecha <= hastaReporte)),
    [pedidos, desdeReporte, hastaReporte]
  );

  const resumenReporte = useMemo(() => {
    const grupos = {};
    pedidosFiltradosReporte.forEach((p) => {
      const clave = claveDelPeriodo(p.fecha, granularidadReporte);
      if (!grupos[clave]) grupos[clave] = { clave, pedidos: 0, entregados: 0, pendientes: 0, totalEstimado: 0 };
      grupos[clave].pedidos += 1;
      if (p.estado === "Entregado") grupos[clave].entregados += 1;
      else grupos[clave].pendientes += 1;
      const precio = productos.find((prod) => prod.id === p.idProducto)?.precio || 0;
      grupos[clave].totalEstimado += precio * p.cantidad;
    });
    return Object.values(grupos).sort((a, b) => b.clave.localeCompare(a.clave));
  }, [pedidosFiltradosReporte, granularidadReporte, productos]);

  const totalesReporte = useMemo(
    () => ({
      pedidos: pedidosFiltradosReporte.length,
      entregados: pedidosFiltradosReporte.filter((p) => p.estado === "Entregado").length,
      pendientes: pedidosFiltradosReporte.filter((p) => p.estado === "Pendiente").length,
      totalEstimado: pedidosFiltradosReporte.reduce((s, p) => s + (productos.find((pr) => pr.id === p.idProducto)?.precio || 0) * p.cantidad, 0),
    }),
    [pedidosFiltradosReporte, productos]
  );

  const exportarReporte = () => {
    exportarExcel("goat-reporte-pedidos", {
      Resumen: resumenReporte.map((r) => ({
        Período: etiquetaPeriodo(r.clave, granularidadReporte),
        Pedidos: r.pedidos,
        Entregados: r.entregados,
        Pendientes: r.pendientes,
        "Total estimado": Number(r.totalEstimado.toFixed(2)),
      })),
      Detalle: pedidosFiltradosReporte.map((p) => ({
        Fecha: p.fecha,
        Producto: p.nombreProducto,
        Cliente: p.cliente,
        Cantidad: p.cantidad,
        Estado: p.estado,
        "Fecha entrega": p.fechaEntrega || "",
      })),
    });
  };

  const crearPedido = () => {
    if (!producto || cantidad <= 0) return;
    setPedidos((prev) => [
      {
        id: uid("PED"),
        fecha,
        cliente: cliente || "Consumidor final",
        idProducto,
        nombreProducto: producto.nombre,
        cantidad: Number(cantidad),
        medioPago,
        estado: "Pendiente",
      },
      ...prev,
    ]);
    setCantidad(1);
    setCliente("");
  };

  const confirmarEntrega = (pedido) => {
    const costoUnit = costoProducto(pedido.idProducto);
    const total = (productos.find((p) => p.id === pedido.idProducto)?.precio || 0) * pedido.cantidad;
    const ganancia = ((productos.find((p) => p.id === pedido.idProducto)?.precio || 0) - costoUnit) * pedido.cantidad;

    // Pasa a Ventas
    setVentas((prev) => [
      { id: uid("VTA"), fecha: todayISO(), cliente: pedido.cliente, idProducto: pedido.idProducto, nombreProducto: pedido.nombreProducto, cantidad: pedido.cantidad, medioPago: pedido.medioPago, total, ganancia },
      ...prev,
    ]);

    // Descuenta stock de producto
    setProductos((prev) => prev.map((p) => (p.id === pedido.idProducto ? { ...p, stock: p.stock - pedido.cantidad } : p)));

    // Descuenta stock de insumos según receta
    const itemsReceta = recetas.filter((r) => r.idProducto === pedido.idProducto);
    if (itemsReceta.length) {
      setInsumos((prev) =>
        prev.map((ins) => {
          const linea = itemsReceta.find((r) => r.idInsumo === ins.id);
          return linea ? { ...ins, stockActual: Math.max(0, ins.stockActual - linea.cantidad * pedido.cantidad) } : ins;
        })
      );
    }

    // Marca el pedido como entregado
    setPedidos((prev) => prev.map((p) => (p.id === pedido.id ? { ...p, estado: "Entregado", fechaEntrega: todayISO() } : p)));
  };

  const cancelarPedido = (id) => {
    if (confirm("¿Cancelar este pedido? No se va a registrar como venta.")) {
      setPedidos((prev) => prev.filter((p) => p.id !== id));
    }
  };

  return (
    <div>
      <header className="mb-6 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="font-display text-3xl font-semibold text-stone-900">Pedidos</h1>
          <p className="text-stone-500 mt-1">Cargá el pedido primero; recién cuando confirmes la entrega pasa a Ventas y se descuenta stock.</p>
        </div>
        <BotonExportar
          onClick={() =>
            exportarExcel("goat-pedidos", {
              Pedidos: pedidos.map((p) => ({
                Fecha: p.fecha,
                Producto: p.nombreProducto,
                Cliente: p.cliente,
                "Medio de pago": p.medioPago,
                Cantidad: p.cantidad,
                Estado: p.estado,
                "Fecha entrega": p.fechaEntrega || "",
              })),
            })
          }
        />
      </header>

      <div className="bg-white rounded-2xl border border-stone-200 p-5 mb-6 grid md:grid-cols-5 gap-3 items-end">
        <Field label="Producto">
          <BuscadorProducto productos={productos} value={idProducto} onChange={setIdProducto} />
        </Field>
        <Field label="Cantidad"><input type="number" min="1" value={cantidad} onChange={(e) => setCantidad(e.target.value)} className="input" /></Field>
        <Field label="Cliente"><input value={cliente} onChange={(e) => setCliente(e.target.value)} placeholder="Opcional" className="input" /></Field>
        <Field label="Medio de pago">
          <select value={medioPago} onChange={(e) => setMedioPago(e.target.value)} className="input">
            <option>Efectivo</option><option>Transferencia</option><option>Tarjeta débito</option><option>Tarjeta crédito</option><option>Mercado Pago</option>
          </select>
        </Field>
        <Field label="Fecha del pedido"><input type="date" value={fecha} onChange={(e) => setFecha(e.target.value)} className="input" /></Field>
      </div>
      <div className="mb-6 flex flex-wrap items-center justify-between gap-3 bg-amber-50 border border-amber-200 rounded-xl px-4 py-3">
        <div className="text-sm text-stone-600">
          Total estimado: <span className="font-mono-num font-semibold">{fmt((producto?.precio || 0) * cantidad)}</span>
        </div>
        <button onClick={crearPedido} className="flex items-center gap-2 bg-amber-700 hover:bg-amber-800 text-white px-4 py-2 rounded-lg text-sm font-medium">
          <Icon name="plus" className="w-4 h-4" /> Crear pedido
        </button>
      </div>

      <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
        <h2 className="font-semibold text-stone-800">Pendientes por cliente ({pendientesPorCliente.length})</h2>
        <button
          onClick={() => setVerListadoAgrupado(true)}
          disabled={pendientes.length === 0}
          title="Suma las cantidades de los productos iguales de todos los pedidos pendientes"
          className="inline-flex items-center gap-1 border border-stone-300 hover:bg-stone-100 disabled:opacity-40 text-stone-700 px-3 py-1.5 rounded-lg text-xs font-medium"
        >
          <Icon name="download" className="w-3.5 h-3.5" /> Listado agrupado
        </button>
      </div>
      <div className="bg-white rounded-2xl border border-stone-200 overflow-hidden overflow-x-auto mb-8">
        <table className="w-full text-sm">
          <thead className="bg-stone-100 text-stone-600 text-xs uppercase tracking-wide">
            <tr>
              <th className="text-left px-4 py-3">Cliente</th>
              <th className="text-right px-4 py-3">Ítems</th>
              <th className="text-right px-4 py-3">Total</th>
              <th className="px-4 py-3 w-96"></th>
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {pendientesPorCliente.length === 0 && (
              <tr><td colSpan={4} className="px-4 py-6 text-center text-stone-400">No hay pedidos pendientes.</td></tr>
            )}
            {pendientesPorCliente.map((g) => (
              <tr key={g.cliente} className="hover:bg-stone-50">
                <td className="px-4 py-3 font-medium">{g.cliente}</td>
                <td className="px-4 py-3 text-right font-mono-num">{g.items.length}</td>
                <td className="px-4 py-3 text-right font-mono-num">{fmt(g.totalCliente)}</td>
                <td className="px-4 py-3 text-right whitespace-nowrap">
                  <button onClick={() => setClienteAImprimir(g)} className="inline-flex items-center gap-1 border border-stone-300 hover:bg-stone-100 text-stone-700 px-3 py-1.5 rounded-lg text-xs font-medium mr-2">
                    <Icon name="download" className="w-3.5 h-3.5" /> Comprobante
                  </button>
                  <button
                    onClick={() => generarEtiquetaCliente(g, productos)}
                    title="Descarga una imagen de 50x80mm para importar en la app Niimbot e imprimir por Bluetooth"
                    className="inline-flex items-center gap-1 border border-stone-300 hover:bg-stone-100 text-stone-700 px-3 py-1.5 rounded-lg text-xs font-medium mr-2"
                  >
                    <Icon name="download" className="w-3.5 h-3.5" /> Etiqueta
                  </button>
                  <button
                    onClick={() => setClienteTicket58(g)}
                    title="Ticket angosto para impresoras térmicas de 58mm (ej. X-Printer XP-58IIH)"
                    className="inline-flex items-center gap-1 border border-stone-300 hover:bg-stone-100 text-stone-700 px-3 py-1.5 rounded-lg text-xs font-medium"
                  >
                    <Icon name="download" className="w-3.5 h-3.5" /> Ticket 58mm
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      <h2 className="font-semibold text-stone-800 mb-2">Pendientes de entrega ({pendientes.length})</h2>
      <div className="bg-white rounded-2xl border border-stone-200 overflow-hidden overflow-x-auto mb-8">
        <table className="w-full text-sm">
          <thead className="bg-stone-100 text-stone-600 text-xs uppercase tracking-wide">
            <tr>
              <th className="text-left px-4 py-3">Fecha</th>
              <th className="text-left px-4 py-3">Producto</th>
              <th className="text-left px-4 py-3">Cliente</th>
              <th className="text-left px-4 py-3">Medio de pago</th>
              <th className="text-right px-4 py-3">Cant.</th>
              <th className="px-4 py-3 w-56"></th>
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {pendientes.length === 0 && (
              <tr><td colSpan={6} className="px-4 py-6 text-center text-stone-400">No hay pedidos pendientes.</td></tr>
            )}
            {pendientes.map((p) => (
              <tr key={p.id} className="hover:bg-stone-50">
                <td className="px-4 py-2 font-mono-num text-stone-500">{p.fecha}</td>
                <td className="px-4 py-2">{p.nombreProducto}</td>
                <td className="px-4 py-2">{p.cliente}</td>
                <td className="px-4 py-2">{p.medioPago}</td>
                <td className="px-4 py-2 text-right font-mono-num">{p.cantidad}</td>
                <td className="px-4 py-2 text-right whitespace-nowrap">
                  <button onClick={() => confirmarEntrega(p)} className="inline-flex items-center gap-1 bg-emerald-700 hover:bg-emerald-800 text-white px-3 py-1.5 rounded-lg text-xs font-medium mr-2">
                    <Icon name="check" className="w-3.5 h-3.5" /> Confirmar entrega
                  </button>
                  <button onClick={() => cancelarPedido(p.id)} className="text-stone-400 hover:text-red-600">
                    <Icon name="trash" className="w-4 h-4" />
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      <button onClick={() => setVerEntregados((v) => !v)} className="text-sm text-stone-500 hover:text-stone-700 flex items-center gap-1 mb-2">
        {verEntregados ? "Ocultar" : "Ver"} entregados ({entregados.length})
      </button>
      {verEntregados && (
        <div className="bg-white rounded-2xl border border-stone-200 overflow-hidden overflow-x-auto">
          <table className="w-full text-sm">
            <thead className="bg-stone-100 text-stone-600 text-xs uppercase tracking-wide">
              <tr>
                <th className="text-left px-4 py-3">Fecha pedido</th>
                <th className="text-left px-4 py-3">Fecha entrega</th>
                <th className="text-left px-4 py-3">Producto</th>
                <th className="text-left px-4 py-3">Cliente</th>
                <th className="text-right px-4 py-3">Cant.</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-stone-100">
              {entregados.map((p) => (
                <tr key={p.id}>
                  <td className="px-4 py-2 font-mono-num text-stone-500">{p.fecha}</td>
                  <td className="px-4 py-2 font-mono-num text-stone-500">{p.fechaEntrega}</td>
                  <td className="px-4 py-2">{p.nombreProducto}</td>
                  <td className="px-4 py-2">{p.cliente}</td>
                  <td className="px-4 py-2 text-right font-mono-num">{p.cantidad}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      <div className="mt-10 pt-8 border-t border-stone-200">
        <header className="mb-4 flex flex-wrap items-center justify-between gap-3">
          <div>
            <h2 className="font-display text-2xl font-semibold text-stone-900">Reporte por fecha</h2>
            <p className="text-stone-500 mt-1 text-sm">Histórico de pedidos (pendientes + entregados) en el rango que elijas. No afecta las listas de arriba.</p>
          </div>
          <BotonExportar onClick={exportarReporte} label="Exportar reporte" />
        </header>

        <FiltroFechas
          desde={desdeReporte} setDesde={setDesdeReporte}
          hasta={hastaReporte} setHasta={setHastaReporte}
          granularidad={granularidadReporte} setGranularidad={setGranularidadReporte}
          onLimpiar={() => { setDesdeReporte(""); setHastaReporte(""); }}
        />

        <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
          <KpiCard label="Pedidos" value={totalesReporte.pedidos} />
          <KpiCard label="Entregados" value={totalesReporte.entregados} accent="emerald" />
          <KpiCard label="Pendientes" value={totalesReporte.pendientes} accent="orange" />
          <KpiCard label="Total estimado" value={fmt(totalesReporte.totalEstimado)} accent="emerald" />
        </div>

        <div className="bg-white rounded-2xl border border-stone-200 overflow-hidden overflow-x-auto">
          <table className="w-full text-sm">
            <thead className="bg-stone-100 text-stone-600 text-xs uppercase tracking-wide">
              <tr>
                <th className="text-left px-4 py-3">Período</th>
                <th className="text-right px-4 py-3">Pedidos</th>
                <th className="text-right px-4 py-3">Entregados</th>
                <th className="text-right px-4 py-3">Pendientes</th>
                <th className="text-right px-4 py-3">Total estimado</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-stone-100">
              {resumenReporte.length === 0 && (
                <tr><td colSpan={5} className="px-4 py-6 text-center text-stone-400">No hay pedidos en el rango seleccionado.</td></tr>
              )}
              {resumenReporte.map((r) => (
                <tr key={r.clave} className="hover:bg-stone-50">
                  <td className="px-4 py-3 font-medium">{etiquetaPeriodo(r.clave, granularidadReporte)}</td>
                  <td className="px-4 py-3 text-right font-mono-num">{r.pedidos}</td>
                  <td className="px-4 py-3 text-right font-mono-num text-emerald-700">{r.entregados}</td>
                  <td className="px-4 py-3 text-right font-mono-num text-orange-600">{r.pendientes}</td>
                  <td className="px-4 py-3 text-right font-mono-num">{fmt(r.totalEstimado)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {clienteAImprimir && (
        <ComprobanteCliente grupo={clienteAImprimir} productos={productos} onClose={() => setClienteAImprimir(null)} />
      )}

      {clienteTicket58 && (
        <ReciboTermico58 grupo={clienteTicket58} productos={productos} onClose={() => setClienteTicket58(null)} />
      )}

      {verListadoAgrupado && (
        <ListadoPendientesAgrupado pendientes={pendientes} onClose={() => setVerListadoAgrupado(false)} />
      )}

      <StyleHelper />
    </div>
  );
}

/* ============ COMPROBANTE IMPRIMIBLE POR CLIENTE ============ */
// Monta su contenido directo en <body>, fuera de #root, para que las reglas
// de impresión puedan ocultar el resto de la app y mostrar solo esto.
function ImprimirPortal({ children }) {
  return createPortal(<div id="zona-imprimible">{children}</div>, document.body);
}

// Antes de cada impresión fijamos el tamaño de página que corresponda
// (hoja A4 para comprobantes/listas, o el ancho angosto de una térmica de tickets).
// Cada botón "Imprimir" llama a esto con la regla que necesita, así conviven
// distintos formatos en la misma app sin pisarse.
function fijarPaginaImpresion(reglaCss) {
  let style = document.getElementById("estilo-pagina-impresion");
  if (!style) {
    style = document.createElement("style");
    style.id = "estilo-pagina-impresion";
    document.head.appendChild(style);
  }
  style.textContent = `@media print { @page { ${reglaCss} } }`;
}
const PAGINA_A4 = "size: A4; margin: 14mm;";
const PAGINA_TICKET_58MM = "size: 58mm auto; margin: 2mm;";

function imprimirComoA4() {
  fijarPaginaImpresion(PAGINA_A4);
  window.print();
}
function imprimirComoTicket58() {
  fijarPaginaImpresion(PAGINA_TICKET_58MM);
  window.print();
}

function ContenidoComprobante({ grupo, filas, total, fechaHoy }) {
  return (
    <div className="p-6">
      <div className="text-center mb-4">
        <img src="/logo.png" alt="Familia GOAT" className="mx-auto" style={{ width: 110, height: "auto" }} />
      </div>
      <div className="text-sm mb-4">
        <div><span className="text-stone-500">Cliente:</span> <strong>{grupo.cliente}</strong></div>
        <div><span className="text-stone-500">Fecha:</span> {fechaHoy}</div>
      </div>
      <table className="w-full text-sm mb-4" style={{ tableLayout: "fixed", borderCollapse: "collapse" }}>
        <colgroup>
          <col style={{ width: "46%" }} />
          <col style={{ width: "14%" }} />
          <col style={{ width: "20%" }} />
          <col style={{ width: "20%" }} />
        </colgroup>
        <thead>
          <tr className="border-b border-stone-300">
            <th className="text-left py-1.5 pr-2">Producto</th>
            <th className="text-right py-1.5 px-1">Cant.</th>
            <th className="text-right py-1.5 px-1">P. unit.</th>
            <th className="text-right py-1.5 px-1">Subtotal</th>
          </tr>
        </thead>
        <tbody>
          {filas.map((f) => (
            <tr key={f.id} className="border-b border-stone-100">
              <td className="py-1.5 pr-2" style={{ wordBreak: "break-word" }}>{f.nombreProducto}</td>
              <td className="py-1.5 px-1 text-right font-mono-num" style={{ whiteSpace: "nowrap" }}>{f.cantidad}</td>
              <td className="py-1.5 px-1 text-right font-mono-num" style={{ whiteSpace: "nowrap" }}>{fmt(f.precioUnitario)}</td>
              <td className="py-1.5 px-1 text-right font-mono-num" style={{ whiteSpace: "nowrap" }}>{fmt(f.subtotal)}</td>
            </tr>
          ))}
        </tbody>
      </table>
      <div className="flex justify-end">
        <div className="text-right">
          <div className="text-xs text-stone-500 uppercase tracking-wide">Total</div>
          <div className="font-mono-num text-2xl font-semibold">{fmt(total)}</div>
        </div>
      </div>
      <div className="text-center text-xs text-stone-400 mt-8">¡Gracias por tu compra!</div>
    </div>
  );
}

function ComprobanteCliente({ grupo, productos, onClose }) {
  const filas = grupo.items.map((p) => {
    const precio = productos.find((prod) => prod.id === p.idProducto)?.precio || 0;
    return { ...p, precioUnitario: precio, subtotal: precio * p.cantidad };
  });
  const total = filas.reduce((s, f) => s + f.subtotal, 0);
  const fechaHoy = new Date().toLocaleDateString("es-AR");

  return (
    <>
      {/* Modal de vista previa en pantalla (no se imprime: #root desaparece al imprimir) */}
      <div className="fixed inset-0 z-50 bg-stone-900/60 flex items-center justify-center p-4">
        <div className="bg-white rounded-2xl w-full max-w-lg max-h-[90vh] overflow-y-auto">
          <div className="flex items-center justify-between px-5 py-3 border-b border-stone-200 sticky top-0 bg-white">
            <h3 className="font-display text-xl">Comprobante — {grupo.cliente}</h3>
            <div className="flex gap-2">
              <button onClick={imprimirComoA4} className="flex items-center gap-2 bg-amber-700 hover:bg-amber-800 text-white px-3 py-1.5 rounded-lg text-sm font-medium">
                <Icon name="download" className="w-4 h-4" /> Imprimir
              </button>
              <button onClick={onClose} className="px-3 py-1.5 rounded-lg text-sm text-stone-500 hover:bg-stone-100">Cerrar</button>
            </div>
          </div>
          <ContenidoComprobante grupo={grupo} filas={filas} total={total} fechaHoy={fechaHoy} />
        </div>
      </div>

      {/* Copia del contenido, montada directo en <body> (fuera de #root) solo para imprimir */}
      <ImprimirPortal>
        <ContenidoComprobante grupo={grupo} filas={filas} total={total} fechaHoy={fechaHoy} />
      </ImprimirPortal>
    </>
  );
}

/* ============ LISTADO DE PENDIENTES AGRUPADOS (para armar/preparar) ============ */
function ContenidoListadoAgrupado({ filas, totalUnidades, totalPedidos, fechaHoy, conDetalle }) {
  return (
    <div className="p-6" style={{ fontSize: "18px", color: "#000" }}>
      <div className="text-center mb-4">
        <img src="/logo.png" alt="Familia GOAT" className="mx-auto" style={{ width: 150, height: "auto" }} />
      </div>
      <div className="text-center mb-4">
        <div className="font-semibold" style={{ fontSize: "26px" }}>Pedidos pendientes — listado agrupado</div>
        <div className="text-stone-600" style={{ fontSize: "16px" }}>Fecha: {fechaHoy} · {totalPedidos} pedido(s)</div>
      </div>
      <table className="w-full mb-4" style={{ tableLayout: "fixed", borderCollapse: "collapse", fontSize: "20px" }}>
        <colgroup>
          <col style={{ width: "7%" }} />
          <col style={{ width: "63%" }} />
          <col style={{ width: "15%" }} />
          <col style={{ width: "15%" }} />
        </colgroup>
        <thead>
          <tr className="border-b border-stone-300">
            <th className="text-left py-2"></th>
            <th className="text-left py-2 pr-2">Producto</th>
            <th className="text-right py-2 px-1">Cant.</th>
            <th className="text-right py-2 px-1">Pedidos</th>
          </tr>
        </thead>
        <tbody>
          {filas.map((f) => (
            <React.Fragment key={f.clave}>
              <tr className={conDetalle ? "" : "border-b border-stone-100"}>
                <td className="py-2">☐</td>
                <td className="py-2 pr-2" style={{ wordBreak: "break-word" }}>{f.nombreProducto}</td>
                <td className="py-2 px-1 text-right font-mono-num" style={{ whiteSpace: "nowrap" }}><strong>{f.cantidad}</strong></td>
                <td className="py-2 px-1 text-right font-mono-num" style={{ whiteSpace: "nowrap" }}>{f.pedidos}</td>
              </tr>
              {conDetalle && (
                <tr className="border-b border-stone-100">
                  <td></td>
                  <td colSpan={3} className="pb-2 pr-2 text-stone-600" style={{ wordBreak: "break-word", fontSize: "15px" }}>
                    {f.detalle.map((d) => `${d.cliente} ×${d.cantidad}`).join(" · ")}
                  </td>
                </tr>
              )}
            </React.Fragment>
          ))}
        </tbody>
      </table>
      <div className="text-right" style={{ fontSize: "20px" }}>
        Total de unidades: <strong className="font-mono-num">{totalUnidades}</strong>
      </div>
    </div>
  );
}

function ListadoPendientesAgrupado({ pendientes, onClose }) {
  const [conDetalle, setConDetalle] = useState(true);
  const filas = useMemo(() => {
    const mapa = {};
    pendientes.forEach((p) => {
      const clave = p.idProducto || p.nombreProducto;
      if (!mapa[clave]) mapa[clave] = { clave, nombreProducto: p.nombreProducto, cantidad: 0, pedidos: 0, porCliente: {} };
      const cant = Number(p.cantidad) || 0;
      mapa[clave].cantidad += cant;
      mapa[clave].pedidos += 1;
      const cli = p.cliente || "Sin cliente";
      mapa[clave].porCliente[cli] = (mapa[clave].porCliente[cli] || 0) + cant;
    });
    Object.values(mapa).forEach((f) => {
      f.detalle = Object.entries(f.porCliente).map(([cliente, cantidad]) => ({ cliente, cantidad }));
    });
    return Object.values(mapa).sort((a, b) => a.nombreProducto.localeCompare(b.nombreProducto, "es"));
  }, [pendientes]);
  const totalUnidades = filas.reduce((s, f) => s + f.cantidad, 0);
  const fechaHoy = new Date().toLocaleDateString("es-AR");
  const contenido = <ContenidoListadoAgrupado filas={filas} totalUnidades={totalUnidades} totalPedidos={pendientes.length} fechaHoy={fechaHoy} conDetalle={conDetalle} />;

  return (
    <>
      <div className="fixed inset-0 z-50 bg-stone-900/60 flex items-center justify-center p-4">
        <div className="bg-white rounded-2xl w-full max-w-lg max-h-[90vh] overflow-y-auto">
          <div className="flex items-center justify-between px-5 py-3 border-b border-stone-200 sticky top-0 bg-white">
            <div>
              <h3 className="font-display text-xl">Listado agrupado</h3>
              <label className="flex items-center gap-1.5 text-xs text-stone-600 cursor-pointer">
                <input type="checkbox" checked={conDetalle} onChange={(e) => setConDetalle(e.target.checked)} />
                Mostrar clientes por producto
              </label>
            </div>
            <div className="flex gap-2">
              <button onClick={imprimirComoA4} className="flex items-center gap-2 bg-amber-700 hover:bg-amber-800 text-white px-3 py-1.5 rounded-lg text-sm font-medium">
                <Icon name="download" className="w-4 h-4" /> Imprimir
              </button>
              <button onClick={onClose} className="px-3 py-1.5 rounded-lg text-sm text-stone-500 hover:bg-stone-100">Cerrar</button>
            </div>
          </div>
          {contenido}
        </div>
      </div>
      <ImprimirPortal>{contenido}</ImprimirPortal>
    </>
  );
}

/* ============ TICKET TÉRMICO 58mm (X-Printer XP-58IIH y similares) ============ */
function ContenidoReciboTermico58({ grupo, filas, total, fechaHoy }) {
  const linea = { borderTop: "1px dashed #000", margin: "6px 0" };
  return (
    <div style={{ fontFamily: "'JetBrains Mono', monospace", fontSize: "11px", padding: "6px 4px", width: "100%", color: "#000" }}>
      <div style={{ textAlign: "center" }}>
        <div style={{ fontWeight: "bold", fontSize: "13px" }}>FAMILIA GOAT</div>
        <div style={{ fontSize: "10px" }}>Frutos Secos Premium</div>
      </div>
      <div style={linea} />
      <div>Fecha: {fechaHoy}</div>
      <div style={linea} />
      {filas.map((f) => (
        <div key={f.id} style={{ marginBottom: 4 }}>
          <div>{f.cantidad}x {f.nombreProducto}</div>
          <div style={{ textAlign: "right" }}>{fmt(f.subtotal)}</div>
        </div>
      ))}
      <div style={linea} />
      <div style={{ display: "flex", justifyContent: "space-between", fontWeight: "bold", fontSize: "13px" }}>
        <span>TOTAL</span><span>{fmt(total)}</span>
      </div>
      <div style={{ textAlign: "center", marginTop: 10, fontSize: "11px", fontWeight: "bold" }}>Alias: familiagoat.ok</div>
      <div style={{ textAlign: "center", marginTop: 4, fontSize: "10px" }}>¡Gracias por tu compra!</div>
    </div>
  );
}

function ReciboTermico58({ grupo, productos, onClose }) {
  const filas = grupo.items.map((p) => {
    const precio = productos.find((prod) => prod.id === p.idProducto)?.precio || 0;
    return { ...p, precioUnitario: precio, subtotal: precio * p.cantidad };
  });
  const total = filas.reduce((s, f) => s + f.subtotal, 0);
  const fechaHoy = new Date().toLocaleDateString("es-AR");

  return (
    <>
      <div className="fixed inset-0 z-50 bg-stone-900/60 flex items-center justify-center p-4">
        <div className="bg-white rounded-2xl w-full max-w-xs max-h-[90vh] overflow-y-auto">
          <div className="flex items-center justify-between px-4 py-3 border-b border-stone-200 sticky top-0 bg-white">
            <h3 className="font-display text-base">Ticket 58mm</h3>
            <div className="flex gap-2">
              <button onClick={imprimirComoTicket58} className="flex items-center gap-1 bg-amber-700 hover:bg-amber-800 text-white px-2.5 py-1.5 rounded-lg text-xs font-medium">
                <Icon name="download" className="w-3.5 h-3.5" /> Imprimir
              </button>
              <button onClick={onClose} className="px-2.5 py-1.5 rounded-lg text-xs text-stone-500 hover:bg-stone-100">Cerrar</button>
            </div>
          </div>
          <div className="p-3 bg-stone-100">
            {/* Vista previa a un ancho aproximado al de un ticket real de 58mm */}
            <div className="bg-white mx-auto shadow-sm" style={{ width: 220 }}>
              <ContenidoReciboTermico58 grupo={grupo} filas={filas} total={total} fechaHoy={fechaHoy} />
            </div>
          </div>
        </div>
      </div>

      <ImprimirPortal>
        <ContenidoReciboTermico58 grupo={grupo} filas={filas} total={total} fechaHoy={fechaHoy} />
      </ImprimirPortal>
    </>
  );
}

/* ============ COMPONENTES: VENTAS ============ */
function Ventas({ ventas }) {
  const [desde, setDesde] = useState("");
  const [hasta, setHasta] = useState("");
  const [granularidad, setGranularidad] = useState("dia");

  const filtradas = useMemo(
    () => ventas.filter((v) => (!desde || v.fecha >= desde) && (!hasta || v.fecha <= hasta)),
    [ventas, desde, hasta]
  );

  const resumen = useMemo(() => {
    const grupos = {};
    filtradas.forEach((v) => {
      const clave = claveDelPeriodo(v.fecha, granularidad);
      if (!grupos[clave]) grupos[clave] = { clave, ventas: 0, unidades: 0, total: 0, ganancia: 0 };
      grupos[clave].ventas += 1;
      grupos[clave].unidades += v.cantidad;
      grupos[clave].total += v.total;
      grupos[clave].ganancia += v.ganancia || 0;
    });
    return Object.values(grupos).sort((a, b) => b.clave.localeCompare(a.clave));
  }, [filtradas, granularidad]);

  const totales = useMemo(
    () => ({
      ventas: filtradas.length,
      unidades: filtradas.reduce((s, v) => s + v.cantidad, 0),
      total: filtradas.reduce((s, v) => s + v.total, 0),
      ganancia: filtradas.reduce((s, v) => s + (v.ganancia || 0), 0),
    }),
    [filtradas]
  );

  const exportar = () => {
    exportarExcel("goat-ventas", {
      Resumen: resumen.map((r) => ({
        Período: etiquetaPeriodo(r.clave, granularidad),
        Ventas: r.ventas,
        Unidades: r.unidades,
        Total: Number(r.total.toFixed(2)),
        Ganancia: Number(r.ganancia.toFixed(2)),
      })),
      Detalle: filtradas.map((v) => ({
        Fecha: v.fecha,
        Producto: v.nombreProducto,
        Cliente: v.cliente,
        "Medio de pago": v.medioPago,
        Cantidad: v.cantidad,
        Total: v.total,
        Ganancia: Number((v.ganancia || 0).toFixed(2)),
      })),
    });
  };

  return (
    <div>
      <header className="mb-6 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="font-display text-3xl font-semibold text-stone-900">Ventas</h1>
          <p className="text-stone-500 mt-1">Historial de ventas confirmadas (pedidos ya entregados).</p>
        </div>
        <BotonExportar onClick={exportar} label="Exportar reporte" />
      </header>

      <FiltroFechas
        desde={desde} setDesde={setDesde}
        hasta={hasta} setHasta={setHasta}
        granularidad={granularidad} setGranularidad={setGranularidad}
        onLimpiar={() => { setDesde(""); setHasta(""); }}
      />

      <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
        <KpiCard label="Ventas" value={totales.ventas} />
        <KpiCard label="Unidades vendidas" value={totales.unidades} />
        <KpiCard label="Ingresos" value={fmt(totales.total)} accent="emerald" />
        <KpiCard label="Ganancia" value={fmt(totales.ganancia)} accent="emerald" />
      </div>

      <h2 className="font-semibold text-stone-800 mb-2">Resumen por {granularidad === "dia" ? "día" : granularidad === "semana" ? "semana" : "mes"}</h2>
      <div className="bg-white rounded-2xl border border-stone-200 overflow-hidden overflow-x-auto mb-8">
        <table className="w-full text-sm">
          <thead className="bg-stone-100 text-stone-600 text-xs uppercase tracking-wide">
            <tr>
              <th className="text-left px-4 py-3">Período</th>
              <th className="text-right px-4 py-3">Ventas</th>
              <th className="text-right px-4 py-3">Unidades</th>
              <th className="text-right px-4 py-3">Total</th>
              <th className="text-right px-4 py-3">Ganancia</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {resumen.length === 0 && (
              <tr><td colSpan={5} className="px-4 py-6 text-center text-stone-400">No hay ventas en el rango seleccionado.</td></tr>
            )}
            {resumen.map((r) => (
              <tr key={r.clave} className="hover:bg-stone-50">
                <td className="px-4 py-3 font-medium">{etiquetaPeriodo(r.clave, granularidad)}</td>
                <td className="px-4 py-3 text-right font-mono-num">{r.ventas}</td>
                <td className="px-4 py-3 text-right font-mono-num">{r.unidades}</td>
                <td className="px-4 py-3 text-right font-mono-num">{fmt(r.total)}</td>
                <td className="px-4 py-3 text-right font-mono-num text-emerald-700">{fmt(r.ganancia)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      <h2 className="font-semibold text-stone-800 mb-2">Detalle</h2>
      <div className="bg-white rounded-2xl border border-stone-200 overflow-hidden overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-stone-100 text-stone-600 text-xs uppercase tracking-wide">
            <tr>
              <th className="text-left px-4 py-3">Fecha</th>
              <th className="text-left px-4 py-3">Producto</th>
              <th className="text-left px-4 py-3">Cliente</th>
              <th className="text-left px-4 py-3">Medio de pago</th>
              <th className="text-right px-4 py-3">Cant.</th>
              <th className="text-right px-4 py-3">Total</th>
              <th className="text-right px-4 py-3">Ganancia</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-stone-100">
            {filtradas.length === 0 && (
              <tr><td colSpan={7} className="px-4 py-6 text-center text-stone-400">Todavía no hay ventas confirmadas en este rango.</td></tr>
            )}
            {filtradas.map((v) => (
              <tr key={v.id} className="hover:bg-stone-50">
                <td className="px-4 py-2 font-mono-num text-stone-500">{v.fecha}</td>
                <td className="px-4 py-2">{v.nombreProducto}</td>
                <td className="px-4 py-2">{v.cliente}</td>
                <td className="px-4 py-2">{v.medioPago}</td>
                <td className="px-4 py-2 text-right font-mono-num">{v.cantidad}</td>
                <td className="px-4 py-2 text-right font-mono-num">{fmt(v.total)}</td>
                <td className="px-4 py-2 text-right font-mono-num text-emerald-700">{fmt(v.ganancia)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <StyleHelper />
    </div>
  );
}

/* ============ COMPONENTES: CALCULADORA PVP ============ */
/* ============ LISTA DE PRECIOS AL PÚBLICO ============ */

// Separa "Mix GOAT Clásico 1kg" en { base: "Mix GOAT Clásico", gramos: 1000 }.
// Si el nombre no termina en un peso reconocible, gramos queda null.
function extraerPesoNombre(nombre) {
  const m = nombre.trim().match(/^(.*?)\s+(\d+(?:[.,]\d+)?)\s*(kgs?|g)\.?$/i);
  if (!m) return { base: nombre.trim(), gramos: null };
  const cantidad = parseFloat(m[2].replace(",", "."));
  const esKg = m[3].toLowerCase().startsWith("kg");
  return { base: m[1].trim(), gramos: Math.round(esKg ? cantidad * 1000 : cantidad) };
}

function ListaPrecios({ productos, setProductos }) {
  const [fecha, setFecha] = useState(todayISO());

  const grupos = useMemo(() => {
    const porCategoria = {};
    productos
      .filter((p) => p.precio > 0)
      .forEach((p) => {
        const categoria = p.categoria?.trim() || "Sin categoría";
        const { base, gramos } = extraerPesoNombre(p.nombre);
        if (!porCategoria[categoria]) porCategoria[categoria] = {};
        if (!porCategoria[categoria][base]) porCategoria[categoria][base] = {};
        porCategoria[categoria][base][gramos ?? "unico"] = p.precio;
      });

    return Object.entries(porCategoria)
      .map(([categoria, productosBase]) => {
        const pesosSet = new Set();
        Object.values(productosBase).forEach((precios) => {
          Object.keys(precios).forEach((k) => { if (k !== "unico") pesosSet.add(Number(k)); });
        });
        const pesos = [...pesosSet].sort((a, b) => b - a);
        const filas = Object.entries(productosBase)
          .map(([nombre, precios]) => ({ nombre, precios }))
          .sort((a, b) => a.nombre.localeCompare(b.nombre, "es"));
        const tieneUnico = filas.some((f) => f.precios.unico != null);
        return { categoria, pesos, filas, tieneUnico };
      })
      .sort((a, b) => a.categoria.localeCompare(b.categoria, "es"));
  }, [productos]);

  const fechaFormateada = useMemo(() => {
    const [y, m, d] = fecha.split("-");
    return `${d}/${m}/${y}`;
  }, [fecha]);

  const exportar = () => {
    const sheets = {};
    grupos.forEach((g) => {
      sheets[g.categoria.slice(0, 31)] = g.filas.map((f) => {
        const fila = { Producto: f.nombre };
        g.pesos.forEach((p) => { fila[`${p}g`] = f.precios[p] != null ? f.precios[p] : ""; });
        if (g.tieneUnico) fila["Precio"] = f.precios.unico != null ? f.precios.unico : "";
        return fila;
      });
    });
    exportarExcel("goat-lista-precios", sheets);
  };

  return (
    <div>
      <header className="mb-6 flex flex-wrap items-center justify-between gap-3">
        <div>
          <h1 className="font-display text-3xl font-semibold text-stone-900">Lista de Precios</h1>
          <p className="text-stone-500 mt-1">Agrupada por categoría, lista para compartir con clientes o imprimir.</p>
        </div>
        <div className="flex flex-wrap gap-2 items-end">
          <Field label="Actualizada al">
            <input type="date" value={fecha} onChange={(e) => setFecha(e.target.value)} className="input" />
          </Field>
          <BotonExportar onClick={exportar} />
          <button onClick={imprimirComoA4} className="flex items-center gap-2 bg-amber-700 hover:bg-amber-800 text-white px-4 py-2 rounded-lg text-sm font-medium">
            <Icon name="download" className="w-4 h-4" /> Imprimir
          </button>
        </div>
      </header>

      {grupos.length === 0 ? (
        <p className="text-sm text-stone-400">No hay productos con precio cargado todavía.</p>
      ) : (
        <div className="bg-white rounded-2xl border border-stone-200 overflow-x-auto">
          <ContenidoListaPrecios grupos={grupos} fechaFormateada={fechaFormateada} />
        </div>
      )}

      <ImprimirPortal>
        <ContenidoListaPrecios grupos={grupos} fechaFormateada={fechaFormateada} />
      </ImprimirPortal>
      <StyleHelper />
    </div>
  );
}

function ContenidoListaPrecios({ grupos, fechaFormateada }) {
  return (
    <div className="p-6">
      <div className="text-center mb-6">
        <img src="/logo.png" alt="Familia GOAT" className="mx-auto mb-2" style={{ width: 130, height: "auto" }} />
        <div className="text-xs text-stone-400 mt-1">Lista de Precios — Actualizada al {fechaFormateada}</div>
      </div>
      {grupos.map((g) => {
        const numColsPrecio = g.pesos.length + (g.tieneUnico ? 1 : 0);
        const anchoProducto = 40; // %
        const anchoPrecio = (100 - anchoProducto) / Math.max(numColsPrecio, 1);
        return (
          <div key={g.categoria} className="mb-6" style={{ breakInside: "avoid" }}>
            <h3 className="font-semibold text-stone-800 uppercase text-xs tracking-wide mb-2 border-b-2 border-stone-800 pb-1">{g.categoria}</h3>
            <table className="w-full text-sm" style={{ tableLayout: "fixed", borderCollapse: "collapse" }}>
              <colgroup>
                <col style={{ width: `${anchoProducto}%` }} />
                {g.pesos.map((p) => <col key={p} style={{ width: `${anchoPrecio}%` }} />)}
                {g.tieneUnico && <col style={{ width: `${anchoPrecio}%` }} />}
              </colgroup>
              <thead>
                <tr className="border-b border-stone-300">
                  <th className="text-left py-1.5 pr-2">Producto</th>
                  {g.pesos.map((p) => <th key={p} className="text-right py-1.5 px-1">{p}g</th>)}
                  {g.tieneUnico && <th className="text-right py-1.5 px-1">Precio</th>}
                </tr>
              </thead>
              <tbody>
                {g.filas.map((f) => (
                  <tr key={f.nombre} className="border-b border-stone-100">
                    <td className="py-1.5 pr-2" style={{ wordBreak: "break-word" }}>{f.nombre}</td>
                    {g.pesos.map((p) => (
                      <td key={p} className="text-right font-mono-num py-1.5 px-1" style={{ whiteSpace: "nowrap" }}>
                        {f.precios[p] != null ? fmt(f.precios[p]) : "—"}
                      </td>
                    ))}
                    {g.tieneUnico && (
                      <td className="text-right font-mono-num py-1.5 px-1" style={{ whiteSpace: "nowrap" }}>
                        {f.precios.unico != null ? fmt(f.precios.unico) : "—"}
                      </td>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        );
      })}
    </div>
  );
}

function CalculadoraPVP({ productos, recetas, costoProducto }) {
  const [idProducto, setIdProducto] = useState(productos[0]?.id || "");
  const [margen, setMargen] = useState(30);
  const producto = productos.find((p) => p.id === idProducto);
  const items = recetas.filter((r) => r.idProducto === idProducto);
  const costo = costoProducto(idProducto);
  const pvpSugerido = costo / (1 - margen / 100);
  const gananciaSugerida = pvpSugerido - costo;
  const margenActual = producto && producto.precio > 0 ? ((producto.precio - costo) / producto.precio) * 100 : null;

  return (
    <div>
      <header className="mb-6">
        <h1 className="font-display text-3xl font-semibold text-stone-900">Calculadora de PVP</h1>
        <p className="text-stone-500 mt-1">Precio de venta sugerido según el costo de la receta y el margen que quieras ganar.</p>
      </header>

      <div className="grid md:grid-cols-2 gap-6">
        <div>
          <label className="text-xs uppercase tracking-wide text-stone-500 font-medium">Producto</label>
          <select value={idProducto} onChange={(e) => setIdProducto(e.target.value)} className="input mt-1 w-full">
            {productos.map((p) => <option key={p.id} value={p.id}>{p.nombre}</option>)}
          </select>

          <div className="mt-4 bg-white rounded-2xl border border-stone-200 overflow-hidden overflow-x-auto">
            <table className="w-full text-sm">
              <thead className="bg-stone-100 text-stone-600 text-xs uppercase"><tr><th className="text-left px-4 py-2">Insumo</th><th className="text-right px-4 py-2">Costo</th></tr></thead>
              <tbody className="divide-y divide-stone-100">
                {items.length === 0 && <tr><td colSpan={2} className="px-4 py-4 text-center text-stone-400">Este producto no tiene receta cargada. Andá a la pestaña Recetas.</td></tr>}
                {items.map((r) => (
                  <tr key={r.idInsumo}>
                    <td className="px-4 py-2">{r.nombreInsumo || r.idInsumo}</td>
                    <td className="px-4 py-2 text-right font-mono-num">{fmt(costoProducto ? (recetas.find(x=>x===r) && 0) : 0)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>

        <div className="bg-white rounded-2xl border border-stone-200 p-5">
          <label className="text-xs uppercase tracking-wide text-stone-500 font-medium">Margen deseado</label>
          <div className="flex items-center gap-3 mt-1">
            <input type="range" min="0" max="80" value={margen} onChange={(e) => setMargen(Number(e.target.value))} className="flex-1" />
            <span className="font-mono-num w-14 text-right">{margen}%</span>
          </div>

          <div className="mt-6 space-y-2">
            <Row label="Costo total (receta)" value={fmt(costo)} />
            <Row label="PVP sugerido" value={fmt(pvpSugerido)} big />
            <Row label="Ganancia por unidad" value={fmt(gananciaSugerida)} accent="emerald" />
            <div className="border-t border-stone-100 my-3" />
            <Row label="Precio actual cargado" value={fmt(producto?.precio || 0)} />
            <Row label="Margen actual" value={margenActual != null ? fmtNum(margenActual, 1) + "%" : "—"} accent={margenActual != null && margenActual < margen ? "orange" : "emerald"} />
          </div>
        </div>
      </div>
      <StyleHelper />
    </div>
  );
}

function Row({ label, value, big, accent }) {
  const colors = { emerald: "text-emerald-700", orange: "text-orange-600" };
  return (
    <div className="flex justify-between items-center">
      <span className="text-sm text-stone-600">{label}</span>
      <span className={`font-mono-num ${big ? "text-xl font-semibold" : ""} ${accent ? colors[accent] : ""}`}>{value}</span>
    </div>
  );
}

// Selector de producto con buscador: se escribe para filtrar y se elige de la lista.
function BuscadorProducto({ productos, value, onChange }) {
  const [abierto, setAbierto] = useState(false);
  const [texto, setTexto] = useState("");
  const ref = useRef(null);
  const sel = productos.find((p) => p.id === value);

  useEffect(() => {
    const cerrar = (e) => { if (ref.current && !ref.current.contains(e.target)) setAbierto(false); };
    document.addEventListener("mousedown", cerrar);
    document.addEventListener("touchstart", cerrar);
    return () => { document.removeEventListener("mousedown", cerrar); document.removeEventListener("touchstart", cerrar); };
  }, []);

  const norm = (s) => String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
  const filtrados = useMemo(() => {
    const palabras = norm(texto).split(/\s+/).filter(Boolean);
    return productos.filter((p) => {
      const base = norm(`${p.nombre} ${p.categoria || ""}`);
      return palabras.every((w) => base.includes(w));
    });
  }, [productos, texto]);

  const elegir = (p) => { onChange(p.id); setAbierto(false); setTexto(""); };

  return (
    <div className="relative" ref={ref}>
      <input
        value={abierto ? texto : sel ? `${sel.nombre} (stock: ${sel.stock})` : ""}
        onFocus={() => { setAbierto(true); setTexto(""); }}
        onChange={(e) => { setTexto(e.target.value); setAbierto(true); }}
        onKeyDown={(e) => {
          if (e.key === "Enter" && filtrados.length > 0) { e.preventDefault(); elegir(filtrados[0]); }
          if (e.key === "Escape") setAbierto(false);
        }}
        placeholder="Buscar producto…"
        className="input"
      />
      {abierto && (
        <div className="absolute z-30 left-0 right-0 mt-1 max-h-64 overflow-y-auto bg-white border border-stone-300 rounded-lg shadow-lg">
          {filtrados.length === 0 && <div className="px-3 py-2 text-sm text-stone-400">Sin resultados</div>}
          {filtrados.map((p) => (
            <button
              type="button"
              key={p.id}
              onClick={() => elegir(p)}
              className={`block w-full text-left px-3 py-2 text-sm hover:bg-amber-50 ${p.id === value ? "bg-amber-100" : ""}`}
            >
              {p.nombre} <span className="text-stone-400">(stock: {p.stock})</span>
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

function Field({ label, children }) {
  return (
    <div>
      <label className="text-xs uppercase tracking-wide text-stone-500 block mb-1">{label}</label>
      {children}
    </div>
  );
}

// Barra reutilizable: rango de fechas + selector de agrupación (día/semana/mes).
function FiltroFechas({ desde, setDesde, hasta, setHasta, granularidad, setGranularidad, onLimpiar }) {
  return (
    <div className="bg-white border border-stone-200 rounded-xl p-4 mb-4 flex flex-wrap gap-3 items-end">
      <Field label="Desde"><input type="date" value={desde} onChange={(e) => setDesde(e.target.value)} className="input" /></Field>
      <Field label="Hasta"><input type="date" value={hasta} onChange={(e) => setHasta(e.target.value)} className="input" /></Field>
      <Field label="Agrupar por">
        <select value={granularidad} onChange={(e) => setGranularidad(e.target.value)} className="input">
          <option value="dia">Día</option>
          <option value="semana">Semana</option>
          <option value="mes">Mes</option>
        </select>
      </Field>
      {(desde || hasta) && (
        <button onClick={onLimpiar} className="text-sm text-stone-500 hover:text-stone-700 underline underline-offset-2 mb-2.5">
          Limpiar filtro
        </button>
      )}
    </div>
  );
}

function StyleHelper() {
  return (
    <style>{`
      .input { border: 1px solid #d6d3d1; border-radius: 0.5rem; padding: 0.5rem 0.75rem; font-size: 0.875rem; width: 100%; background: white; }
      .input:focus { outline: none; box-shadow: 0 0 0 2px #b45309; border-color: #b45309; }
    `}</style>
  );
}
