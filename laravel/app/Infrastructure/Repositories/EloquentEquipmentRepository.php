<?php

namespace App\Infrastructure\Repositories;

use App\Domain\Equipment\Entities\Equipment as EquipmentEntity;
use App\Domain\Equipment\Repositories\EquipmentRepositoryInterface;
use App\Models\Equipment;
use Illuminate\Pagination\LengthAwarePaginator;

class EloquentEquipmentRepository implements EquipmentRepositoryInterface
{
    public function all(array $filters = []): LengthAwarePaginator
    {
        $query = Equipment::with(['typeEquip', 'manufacturer', 'situation', 'createdBy', 'transfer.sector'])
            ->orderBy('id', 'desc');

        if (!empty($filters['tombo'])) {
            $query->where('tombo', 'like', "%{$filters['tombo']}%");
        }
        if (!empty($filters['specifications'])) {
            $query->where('specifications', 'like', "%{$filters['specifications']}%");
        }
        if (!empty($filters['types_equip_id'])) {
            $query->where('types_equip_id', $filters['types_equip_id']);
        }
        if (!empty($filters['manufacturer_id'])) {
            $query->where('manufacturer_id', $filters['manufacturer_id']);
        }
        if (!empty($filters['situation_id'])) {
            $query->where('situation_id', $filters['situation_id']);
        }
        if (isset($filters['transferred'])) {
            $filters['transferred']
                ? $query->whereHas('transfer')
                : $query->whereDoesntHave('transfer');
        }

        return $query->paginate($filters['per_page'] ?? 15);
    }

    public function findById(int $id): ?EquipmentEntity
    {
        $model = Equipment::with(['typeEquip', 'manufacturer', 'situation', 'createdBy', 'updatedBy'])->find($id);
        return $model ? EquipmentEntity::fromArray($model->toArray()) : null;
    }

    public function findByTombo(int $tombo): ?EquipmentEntity
    {
        $model = Equipment::where('tombo', $tombo)->first();
        return $model ? EquipmentEntity::fromArray($model->toArray()) : null;
    }

    public function create(EquipmentEntity $equipment): EquipmentEntity
    {
        $model = Equipment::create($equipment->toArray());
        return EquipmentEntity::fromArray($model->fresh()->toArray());
    }

    public function update(int $id, EquipmentEntity $equipment): EquipmentEntity
    {
        $model = Equipment::findOrFail($id);
        $model->update($equipment->toArray());
        return EquipmentEntity::fromArray($model->fresh()->toArray());
    }

    public function delete(int $id): bool
    {
        return Equipment::findOrFail($id)->delete();
    }

    public function existsByTombo(int $tombo, ?int $excludeId = null): bool
    {
        $query = Equipment::where('tombo', $tombo);
        if ($excludeId) {
            $query->where('id', '!=', $excludeId);
        }
        return $query->exists();
    }

    public function countByType(): array
    {
        return Equipment::selectRaw('COUNT(types_equip_id) as count, types_equip_id')
            ->with('typeEquip:id,name')
            ->groupBy('types_equip_id')
            ->get()
            ->map(fn($e) => ['count' => $e->count, 'name' => $e->typeEquip?->name])
            ->toArray();
    }

    public function countBySituation(): array
    {
        return Equipment::selectRaw('COUNT(situation_id) as count, situation_id')
            ->with('situation:id,name,color')
            ->groupBy('situation_id')
            ->get()
            ->map(fn($e) => ['count' => $e->count, 'name' => $e->situation?->name, 'color' => $e->situation?->color])
            ->toArray();
    }

    public function countByManufacturer(): array
    {
        return Equipment::selectRaw('COUNT(manufacturer_id) as count, manufacturer_id')
            ->with('manufacturer:id,name')
            ->groupBy('manufacturer_id')
            ->get()
            ->map(fn($e) => ['count' => $e->count, 'name' => $e->manufacturer?->name])
            ->toArray();
    }

    public function recentlyAdded(int $limit = 5): array
    {
        return Equipment::with(['typeEquip:id,name', 'situation:id,name,color'])
            ->orderBy('created_at', 'desc')
            ->limit($limit)
            ->get()
            ->toArray();
    }
}
