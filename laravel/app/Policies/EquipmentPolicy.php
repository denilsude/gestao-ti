<?php

namespace App\Policies;

use App\Models\Equipment;
use App\Models\User;

class EquipmentPolicy
{
    /**
     * All authenticated users can view equipments.
     */
    public function viewAny(User $user): bool
    {
        return true;
    }

    public function view(User $user, Equipment $equipment): bool
    {
        return true;
    }

    /**
     * Only Admins and Operacionais can create.
     */
    public function create(User $user): bool
    {
        return in_array($user->user_level, [1, 2]);
    }

    /**
     * Only Admins and Operacionais can update.
     */
    public function update(User $user, Equipment $equipment): bool
    {
        return in_array($user->user_level, [1, 2]);
    }

    /**
     * Only Admins can delete.
     */
    public function delete(User $user, Equipment $equipment): bool
    {
        return $user->isAdmin();
    }
}
