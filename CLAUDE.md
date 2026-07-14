# CLAUDE.md

Guía de trabajo para este repositorio.

## Modelo de branching

Se usa un **GitHub Flow simplificado**, priorizando simpleza y acceso fácil a versiones anteriores.

- `main` es la rama principal y siempre debe quedar en estado funcional/estable.
- Para cualquier tarea o script nuevo, crear una rama corta desde `main`: `feature/<nombre-corto>` (ej. `feature/reporte-ventas`).
- Al terminar la tarea, fusionar la rama a `main` y luego eliminarla. El historial queda conservado en `main` a través de los commits.
- Commits frecuentes y con mensajes descriptivos, para poder rastrear o revertir cambios puntuales sin perder trabajo.
- Usar **tags** (ej. `v1.0`, `2026-07-13`) para marcar versiones estables de un reporte o script importante, de modo que sea trivial volver a ellas con `git checkout <tag>`.
- No hacer `force-push` ni reescribir el historial de `main`.

## Antes de empezar a trabajar

Cada vez que se vaya a iniciar o retomar trabajo en el repo:

1. `git status` — revisar que no haya cambios sin commitear pendientes de una sesión anterior.
2. `git fetch` + `git pull` (o `git pull origin main`) sobre `main` — ponerse al día con el remoto antes de crear una rama nueva.
3. Crear la rama de feature desde el `main` ya actualizado.
4. Si se retoma una rama de feature existente, hacer `git pull` sobre esa rama y revisar si `main` avanzó mientras tanto (`git log main..HEAD` / `git log HEAD..main`) para decidir si conviene actualizarla (`merge` o `rebase`) antes de seguir.
5. Antes de fusionar a `main`, verificar que no haya conflictos (`git merge main` o `git status` tras el intento de fusión) y resolverlos localmente antes de subir.
6. Nunca sobrescribir cambios sin revisar antes (`git status` previo a cualquier `checkout`, `restore`, `reset` o `clean`).
