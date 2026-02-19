<?php

namespace App\Services;

use App\Domain\Equipment\Entities\Maintenance;
use App\Domain\Equipment\Repositories\MaintenanceRepositoryInterface;
use Illuminate\Pagination\LengthAwarePaginator;

class MaintenanceService
{
    public function __construct(
        private readonly MaintenanceRepositoryInterface $maintenanceRepo,
    ) {}

    public function list(array $filters = []): LengthAwarePaginator
    {
        return $this->maintenanceRepo->all($filters);
    }

    public function findById(int $id): Maintenance
    {
        $maintenance = $this->maintenanceRepo->findById($id);
        if (!$maintenance) {
            abort(404, 'Manutenção não encontrada.');
        }
        return $maintenance;
    }

    public function create(array $data, int $userId): Maintenance
    {
        $entity = Maintenance::fromArray(array_merge($data, ['created_by' => $userId]));
        return $this->maintenanceRepo->create($entity);
    }

    public function update(int $id, array $data, int $userId): Maintenance
    {
        $entity = Maintenance::fromArray(array_merge($data, ['created_by' => $userId, 'updated_by' => $userId]));
        return $this->maintenanceRepo->update($id, $entity);
    }

    public function complete(int $id, string $completedDate, ?float $cost, int $userId): bool
    {
        return $this->maintenanceRepo->complete($id, $completedDate, $cost, $userId);
    }

    public function delete(int $id): bool
    {
        return $this->maintenanceRepo->delete($id);
    }

    public function schedule(): array
    {
        return [
            'upcoming' => $this->maintenanceRepo->upcoming(30),
            'overdue'  => $this->maintenanceRepo->overdue(),
        ];
    }
}
