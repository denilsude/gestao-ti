<?php

namespace App\Infrastructure\Repositories;

use App\Domain\Equipment\Entities\Maintenance as MaintenanceEntity;
use App\Domain\Equipment\Repositories\MaintenanceRepositoryInterface;
use App\Models\Maintenance;
use Illuminate\Pagination\LengthAwarePaginator;

class EloquentMaintenanceRepository implements MaintenanceRepositoryInterface
{
    public function all(array $filters = []): LengthAwarePaginator
    {
        $query = Maintenance::with(['equipment:id,tombo,specifications', 'maintenanceType:id,name', 'createdBy:id,name'])
            ->orderBy('scheduled_date', 'asc');

        if (!empty($filters['equipment_id'])) {
            $query->where('equipment_id', $filters['equipment_id']);
        }
        if (!empty($filters['status'])) {
            $query->where('status', $filters['status']);
        }
        if (!empty($filters['maintenance_type_id'])) {
            $query->where('maintenance_type_id', $filters['maintenance_type_id']);
        }

        return $query->paginate($filters['per_page'] ?? 15);
    }

    public function findById(int $id): ?MaintenanceEntity
    {
        $model = Maintenance::find($id);
        return $model ? MaintenanceEntity::fromArray($model->toArray()) : null;
    }

    public function findByEquipmentId(int $equipmentId): array
    {
        return Maintenance::with(['maintenanceType:id,name'])
            ->where('equipment_id', $equipmentId)
            ->orderBy('scheduled_date', 'desc')
            ->get()
            ->toArray();
    }

    public function upcoming(int $days = 30): array
    {
        return Maintenance::with(['equipment:id,tombo,specifications', 'maintenanceType:id,name'])
            ->upcoming($days)
            ->orderBy('scheduled_date', 'asc')
            ->get()
            ->toArray();
    }

    public function overdue(): array
    {
        return Maintenance::with(['equipment:id,tombo,specifications', 'maintenanceType:id,name'])
            ->overdue()
            ->orderBy('scheduled_date', 'asc')
            ->get()
            ->toArray();
    }

    public function create(MaintenanceEntity $maintenance): MaintenanceEntity
    {
        $model = Maintenance::create($maintenance->toArray());
        return MaintenanceEntity::fromArray($model->fresh()->toArray());
    }

    public function update(int $id, MaintenanceEntity $maintenance): MaintenanceEntity
    {
        $model = Maintenance::findOrFail($id);
        $model->update($maintenance->toArray());
        return MaintenanceEntity::fromArray($model->fresh()->toArray());
    }

    public function complete(int $id, string $completedDate, ?float $cost, int $userId): bool
    {
        return Maintenance::findOrFail($id)->update([
            'status'         => 'concluida',
            'completed_date' => $completedDate,
            'cost'           => $cost,
            'updated_by'     => $userId,
        ]);
    }

    public function delete(int $id): bool
    {
        return Maintenance::findOrFail($id)->delete();
    }
}
