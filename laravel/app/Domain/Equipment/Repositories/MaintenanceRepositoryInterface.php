<?php

namespace App\Domain\Equipment\Repositories;

use App\Domain\Equipment\Entities\Maintenance;
use Illuminate\Pagination\LengthAwarePaginator;

interface MaintenanceRepositoryInterface
{
    public function all(array $filters = []): LengthAwarePaginator;
    public function findById(int $id): ?Maintenance;
    public function findByEquipmentId(int $equipmentId): array;
    public function upcoming(int $days = 30): array;
    public function overdue(): array;
    public function create(Maintenance $maintenance): Maintenance;
    public function update(int $id, Maintenance $maintenance): Maintenance;
    public function complete(int $id, string $completedDate, ?float $cost, int $userId): bool;
    public function delete(int $id): bool;
}
